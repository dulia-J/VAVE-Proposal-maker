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
   - **Track A（`COST_L1 / COST_L1_MIXED / COST_L2`）**：存在真实/锚点人民币基准单价时，按 `1 - Π(1 - r_k)` 计算组合净降本率后核算 **A 账**（单车与生命周期年化降本）、**B 账**（工装模具投资）、**C 账**（试验验证费用），以及 `1.0× / 0.85× / 0.70×` 三情景静态回收期（月）与 `0.48×` 极压参考值；基准回收期超过 `max_payback_months` 时立即触发 **`LOOP-03_TRIGGERED`**。
   - **Track B（`COST_L3`，无 CNY 基线单价）**：**严禁编造任何 CNY 单车降本、年化金额或回收期月数**（相关字段恒为 `None`），强制保留 `YS_NO_ACTUAL_COST_CI_ONLY`，仅输出去重净降幅对比目标与 **盈亏平衡总成基准单价门槛 $P_{\text{breakeven}}$**。
2. **`MUTEX-*` 互斥组消歧与同件乘法衰减**：同一 `MUTEX-*` 互斥组内仅允许 **1 项主推提案 (`PRIMARY_SELECTED`)** 计入组合净降本与 B+C 投入，其余强制标为 **`HOLD_BACKUP`** 并从账面剔除；同一物理零件上的多簇正降幅强制按 $1 - \prod_k(1 - r_k)$ 乘法衰减，严禁线性叠加突破单件成本上限。
3. **诚实目标缺口（`TARGET_GAP_REPORT`）**：组合去重净降幅低于 `target_saving_rate` 时，如实签发 `TARGET_GAP_REPORT`（含 `P5/target_gap_report.md`）并列明所需外部 SOR/硬点放宽授权，严禁虚增降幅凑数。
4. **`GATE-03` 防自签门禁**：当 `P0` 识别 `host_home_post == "RD"` 时，必须由非 RD 独立职能（如 `CE / VE / 财务 / 质量`）复核签字（`independent_reviewer`），否则挂起为 `HOLD_GATE_03` 禁止放行 `GO`。

## 渐进式参考规则
- 双轨防编造 ROI 公式、`MUTEX-*` 与 `GATE-03` 细则：[ref-p5-dual-track-roi-and-mutex.md](./references/ref-p5-dual-track-roi-and-mutex.md)

## 可执行决策器
- P5 双轨 ROI 与组合决策脚本：[p5_roi_decision.py](./scripts/p5_roi_decision.py)

## 标准执行步骤
1. 可选先用状态机生成 P5 输入骨架：
   `python .agents/skills/vave-orchestrator/scripts/pipeline_state.py scaffold --run-dir outputs/audit_trail/<run_id> --phase P5`
2. 运行 P5 ROI 决策脚本（自动核验 B+C 数据属性 `QUOTED_VENDOR`/`ESTIMATED_ENGINEERING`/`ZERO_INVESTMENT` 并调用 `sync_final_deliverables_with_p5` 同步权威回写 `outputs/final/` 消除 `P4_PREVIEW_PENDING_P5`）：
   `python .agents/skills/vave-p5-roi-decision/scripts/p5_roi_decision.py --run-dir outputs/audit_trail/<run_id> [--p5-input <p5_input.json>]`
3. 触发独立 QA 门禁验签（含 `QA-P5-06` 终版回写校验）：
   `python .agents/skills/vave-qa-gatekeeper/scripts/qa_gate_runner.py --phase P5 --run-dir outputs/audit_trail/<run_id>`
4. 若输出 `LOOP-03_TRIGGERED`，执行状态机回环重算或熔断人工裁决：
   `python .agents/skills/vave-orchestrator/scripts/pipeline_state.py loopback --run-dir outputs/audit_trail/<run_id> --loop LOOP-03 --reason "<静态回收期超期说明>"`
