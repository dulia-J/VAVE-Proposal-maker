---
name: vave-p0-p1-intake-cost
description: >-
  Executes Phase 0 RD input mandatory-field validation and Phase 1 four-segment
  cost baselining with zero-fallback dictionary matching and anti-fabrication
  modes (COST_L1/L2/L3). Use during P0/P1 of the VAVE workflow to block incomplete
  inputs and build traceable cost baselines.
---

# P0 输入体检与 P1 四段式成本基线 (`vave-p0-p1-intake-cost`)

## 入口前置守卫与防污染规则
- 若独立调用且未提供有效路径、非 `.xlsx` 或缺少 `RD-BOM输入表` / `项目上下文与商业约束卡`（含 `bom_level` 表头），立即停止且不建目录，直接按 [vave-proposal-maker](../vave-proposal-maker/SKILL.md) 规范通过 [p0_input_validator.py](./scripts/p0_input_validator.py) 返回《VAVE Skill 操作指引》。
- **防污染与去过拟合**：支持 `L1..Ln` 任意深度 BOM 及金属/高分子/电子/线束多品类材料工艺；`P1` 执行前强制核验 `P0/gate_report.json` 哈希血缘，严禁读取历史 `outputs/`，多层通用子组件按公开费率估算并强制挂 `YS_GENERIC_SUBASSY_RATE`。

## 渐进式参考规范
- 三级必填规则、完整 43 行成本字典与缺口补齐规范：[ref-intake-governance-and-dict.md](./references/ref-intake-governance-and-dict.md)
- SOP-E1 绑定与四段式公式细节：[sop-e1-binding.md](./references/sop-e1-binding.md)

## 可执行脚本
- P0 输入校验器：[p0_input_validator.py](./scripts/p0_input_validator.py)
- P1 四段式成本引擎：[p1_cost_engine.py](./scripts/p1_cost_engine.py)

## 执行步骤
1. **运行 P0 硬阻断校验**：
   `python .agents/skills/vave-p0-p1-intake-cost/scripts/p0_input_validator.py --input <xlsx> --run-dir outputs/audit_trail/<run_id>`
   - 若返回退出码 `2`（`BLOCKED`），立即停止下游步骤，将 `P0/missing_data_checklist.md` 提交给用户/RD 补齐。
2. **P0 独立质检放行**：必须由**独立只读 QA 子代理**（`invoke_subagent`）运行 `vave-qa-gatekeeper` 对 `P0` 签发 `gate_report.json (PASS/BLOCKED)`（P0 脚本自身不再直写 `gate_report.json`）。
3. **运行 P1 成本基线计算**：
   `python .agents/skills/vave-p0-p1-intake-cost/scripts/p1_cost_engine.py --run-dir outputs/audit_trail/<run_id>`
   - 严禁对未录入字典的材料/工艺/表面处理/BOP 做任何静默兜底估值；
   - `COST_L3` 下严禁生成人民币合同单价，仅输出 `ci_share` 与 `est_index`，并强制挂载 `YS_NO_ACTUAL_COST_CI_ONLY` 与 `YS_NO_CAL_CLOSED`。
4. **P1 独立质检放行**：必须由**独立只读 QA 子代理**运行 `qa_gate_runner.py --phase P1` 独立重算四段式成本、`ΣCI=100%`、全叶子件覆盖与逐行 `evidence_source` 合法性。
