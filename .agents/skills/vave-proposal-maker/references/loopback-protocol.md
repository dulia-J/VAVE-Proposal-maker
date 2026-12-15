# 跨阶段回退、重试上限与熔断协议 (`LOOP-01 ~ LOOP-04`)

## 1. 阶段门禁退回与重试上限
| 异常类型 | 退回目标 | 最大重试上限 | 超限熔断动作 |
|---|---|---|---|
| **P0 输入缺失 / 拓扑断链 / 字典未命中** | **不重试，立即中止** | `0` 次 | 立即写入 `P0/missing_data_checklist.md` 与 `P0/gate_report.json (BLOCKED)`，冻结下游一切步骤。 |
| **P1 ~ P5 出口门禁 `FAIL`** | 退回当前阶段执行 Skill（附带 `gate_report.json` 失败断言） | `2` 次 | 第 2 次返工后仍 `FAIL` → 触发硬熔断，保留现场并输出《阶段门禁熔断与人工介入清单》。 |
| **`LOOP-01`（P2a 发现安全/装配功能漏项或法规边界不清）** | 回退 `P1` 补核边界（归档并重置 `P1..P5`） | `1` 次 | 触发 `LOOP_CIRCUIT_BREAKER`（RC=2），提请 RD 补充 SOR/法规边界后再重跑。 |
| **`LOOP-02`（P4 高降本创意全部被安全/红线门禁否决）** | 回退 `P3` 求解技术/物理矛盾重构方案（归档并重置 `P3..P5`） | `1` 次 | 触发 `LOOP_CIRCUIT_BREAKER`（RC=2），如实交付当前合规方案集（严禁放松安全红线或降标凑数）。 |
| **`LOOP-03`（P5 Track A 基准回收期超过 `max_payback_months`）** | 回退 `P4` 切换低投入/高复用方案组合（归档并重置 `P4..P5`） | `1` 次 | 触发 `LOOP_CIRCUIT_BREAKER`（RC=2），移交财务/PM 裁决投资预算。 |

## 2. 自动化回环与熔断命令（`pipeline_state.py loopback`）
- 执行指令：`python .agents/skills/vave-proposal-maker/scripts/pipeline_state.py loopback --run-dir outputs/audit_trail/<run_id> --loop <LOOP-01|LOOP-02|LOOP-03> --reason "<触发原因>"`
- 自动动作：将目标阶段及下游目录完整归档至 `_loopback_history/<LOOP>_attempt<n>_<ts>/`，清理对应阶段残留 `gate_report.json` 并重置 `phase_status="PENDING"`、`retry_counts=0`；超过 `MAX_LOOPS=1` 立即置 `status="LOOP_CIRCUIT_BREAKER"` 并返回退出码 `2`。
- **`LOOP-04`（P7 预留契约）**：P7 DV/PV 试验未通过 → 冻结主 ECN 并激活 P5/P6 留存的 `HOLD_BACKUP` 互斥备选方案。

## 3. 状态锁定规则
- `pipeline_state.py` 维护 `outputs/audit_trail/<run_id>/pipeline_state.json`。
- 解锁任意阶段 `P(k)` 前，必须通过 `verify_full_upstream_chain()` 验证 `P0..P(k-1)` 全上游 `gate_report.json` 的 `status == "PASS"`、无熔断锁定（`CIRCUIT_BREAKER_TRIPPED` / `LOOP_CIRCUIT_BREAKER` / `BLOCKED`）且全链哈希未被篡改；任何人工、生产脚本或 `record-gate` 均不得绕过门禁或熔断强行推进。
