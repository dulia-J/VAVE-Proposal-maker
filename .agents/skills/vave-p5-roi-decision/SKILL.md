---
name: vave-p5-roi-decision
description: >-
  Executes Phase 5 dual-track anti-fabrication ROI decision, MUTEX-* portfolio
  deduplication, same-part multiplicative saving aggregation, TARGET_GAP_REPORT
  generation, and GATE-03 independent sign-off verification after P4 passes QA.
---

# P5 三账双轨 ROI 与组合决策门禁 (`vave-p5-roi-decision`)

## 入口前置守卫
- 推进前必须通过独立质检层 [vave-qa-gatekeeper](../vave-qa-gatekeeper/SKILL.md) 校验 `outputs/audit_trail/<run_id>/P4/gate_report.json`（`status == "PASS"`、`input_sha256` 一致、所有上游产物 SHA-256 完整）。
- 严禁读取 `outputs/final/` 下其他历史报告或跨 `run_id` 目录的数据；若提供 `--p5-input`，必须位于当前 `run_dir` 内或隔离区，不得引用其他运行批次目录。

## 核心防编造与组合去重铁律
1. **双轨 ROI 物理隔离**：
   - **Track A（`COST_L1 / COST_L1_MIXED / COST_L2`）**：存在真实/锚点人民币基准单价时，按 `CALC:` 分件比例归因与 `1 - Π(1 - r_k)` 计算组合净降本率后核算 **A 账**（含扣除最长实施周期 `lead_time_months/12` 后的有效生命周期净收益与单提案 ROI 排名）、**B 账**（工装模具投资，簇内顺序无关取 `max` 且严禁 P5 静默清零 P3 正投入）、**C 账**（试验验证费用），以及 `1.0× / 0.85× / 0.70×` 三情景、`0.48×` 极压与 `1.30× B+C` 超支压力回收期；**`1.00×` 或 `0.70×` 任一超出 `max_payback_months` 时立即触发 `LOOP-03_TRIGGERED`**。
   - **Track B（`COST_L3`，无 CNY 基线单价）**：**严禁编造任何 CNY 单车降本、年化金额或回收期月数**（相关字段恒为 `None`），强制保留 `YS_NO_ACTUAL_COST_CI_ONLY`，仅输出去重净降幅对比目标与 **盈亏平衡总成基准单价门槛 $P_{\text{breakeven}}$**。
2. **`MUTEX-*` 互斥组消歧与同件乘法衰减**：同一 `MUTEX-*` 互斥组内仅允许 **1 项主推提案 (`PRIMARY_SELECTED`)** 计入组合净降本与 B+C 投入，其余强制标为 **`HOLD_BACKUP`** 并从账面剔除（无效 `mutex_primary_override` 立即阻断）；同一物理零件上的多簇正降幅按 `CALC:` 精确权重归因并执行 $1 - \prod_k(1 - r_k)$ 乘法衰减，严禁均匀平摊或线性叠加突破单件成本上限。
3. **诚实目标缺口（`TARGET_GAP_REPORT`）**：组合去重净降幅低于 `target_saving_rate` 时，如实签发 `TARGET_GAP_REPORT`（含 `P5/target_gap_report.md`）并列明所需外部 SOR/硬点放宽授权，严禁虚增降幅凑数。
4. **`GATE-03` 防自签门禁与条件放行锁**：当 `P0` 识别 `host_home_post ∈ {"RD", "UNDECLARED"}` 时，必须提供外部非 RD 实名复核人（非 `TODO`/非 AI）+**`approval_ref` 批复编号 + `approval_timestamp` 时间戳** 方可放行，否则锁定 `HOLD_GATE_03`；且只要存在 `YS_AI_PRELIMINARY_SCORE / YS_ESTIMATED_BC_INVESTMENT / YS_NO_TEST_TRUTH / YS_NO_CAL_CLOSED / YS_UNDECLARED_HOST_POST` 任一假设黄签，严禁签发无条件 `GO`（上限 `CONDITIONAL_GO`）。

## 渐进式参考规则
- 双轨防编造 ROI 公式、`MUTEX-*` 与 `GATE-03` 细则：[ref-p5-dual-track-roi-and-mutex.md](./references/ref-p5-dual-track-roi-and-mutex.md)

## 可执行决策器
- P5 双轨 ROI 与组合决策脚本：[p5_roi_decision.py](./scripts/p5_roi_decision.py)

## 标准执行步骤
1. 可选先用状态机生成 P5 输入骨架：
   `python .agents/skills/vave-proposal-maker/scripts/pipeline_state.py scaffold --run-dir outputs/audit_trail/<run_id> --phase P5`
2. 运行 P5 ROI 决策脚本（自动核验 B+C 数据属性 `QUOTED_VENDOR`/`ESTIMATED_ENGINEERING`/`ZERO_INVESTMENT` 并调用 `sync_final_deliverables_with_p5` 同步权威回写 `outputs/final/` 消除 `P4_PREVIEW_PENDING_P5`）：
   `python .agents/skills/vave-p5-roi-decision/scripts/p5_roi_decision.py --run-dir outputs/audit_trail/<run_id> [--p5-input <p5_input.json>]`
3. 触发**独立只读 QA 子代理**门禁验签（含 `QA-P5-06` 终版回写后全量数值与污染重检，以及真人工 `GATE-03` 外部凭据核验；严禁生产代理自填虚拟姓名放行）：
   `python .agents/skills/vave-qa-gatekeeper/scripts/qa_gate_runner.py --phase P5 --run-dir outputs/audit_trail/<run_id> --verifier-mode INDEPENDENT_SUBAGENT`
4. 若输出 `LOOP-03_TRIGGERED`，执行状态机回环重算或熔断人工裁决：
   `python .agents/skills/vave-proposal-maker/scripts/pipeline_state.py loopback --run-dir outputs/audit_trail/<run_id> --loop LOOP-03 --reason "<静态回收期超期说明>"`
