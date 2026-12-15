---
name: vave-p3-innovation
description: >-
  Executes Phase 3 five-lens VAVE innovation (First Principles, TRIZ, Teardown/Benchmark,
  DFMA/ECRS, Material/Process/BOP) and P3-6 divergence convergence pool aggregation
  with strict target coverage and anti-fabrication provenance. Use after P2 passes its QA gate.
---

# P3 五维创新发散与 P3-6 收敛总池 (`vave-p3-innovation`)

## 入口前置守卫与防污染规则
- 若独立调用时缺少合法 RD `.xlsx` 输入或上游 `outputs/audit_trail/<run_id>/P2/`（`P2` 门禁 `PASS` 且哈希校验通过），立即停止且不建目录，并按 [vave-proposal-maker](../vave-proposal-maker/SKILL.md) 返回《VAVE Skill 操作指引》。
- **防污染与去过拟合**：`p3_input` 必须位于当前 `run_dir` 内，严禁引用历史 `outputs/`、模板示例件号或跨品类假设；优化层级通用支持 `L1系统架构级 | L2跨组件架构级 | L3穿透单件级 | Ln底层单件级`。

## 渐进式参考规范
- 降幅推导溯源与无实件拆解防幻觉准则：[ref-innovation-evidence-and-teardown-policy.md](./references/ref-innovation-evidence-and-teardown-policy.md)
- P3-6 多维收敛与同源去重标注规范（补齐原无 SOP 缺口）：[ref-p36-convergence-and-dedup.md](./references/ref-p36-convergence-and-dedup.md)
- 基准 SOP：[SOP-I1](../../../SOPs/SOP-I1-第一性原理降本创新流程.md) ~ [SOP-I5](../../../SOPs/SOP-I5-材工切换与BOP平台化流程.md)

## 可执行脚本
- P3 聚合与覆盖度校验脚本：[p3_pool_aggregator.py](./scripts/p3_pool_aggregator.py)

## 执行步骤
1. **逐页完成 `P3-1 ~ P3-5` 结构化深度推理（或合法 `APPLICABILITY_WAIVER`）**：
   - 活跃页必须包含 `§A` 上游弹药包、`§B` 方法论专属结构化 `reasoning_matrix`（`list[dict]` 含 `reasoning_id`，禁口号字符串）、`§C` 标准化创意（`>=1` 条，含四级因果血缘 `source_p2_channel`/`fast_route_ref`/`derived_from_reasoning_id`/`bom_feature_anchor` 及 `offsetting_cost_risk`，严禁生产池混入 `REJECT-TEST` 废案）；
   - `P3-3` 若无实件拆解测绘报告，严禁伪造竞品实测数据，必须挂载 `YS_NO_TEARDOWN_TRUTH`；
   - 所有创意必须绑定当前 BOM 真实件号（与 `target_fn_ids` 在 P2c 有非零交集）、通过 `Anti-Phantom-Feature` 与材料成本方向性校验（高单价切换须有量化对冲）、显式提供 `bc_cost_grade`/`bc_cost_source`、给出可通过精确件号 AST 机算的 `CALC:` `saving_derivation` 公式，统一挂载 `YS_NO_CAL_CLOSED`（`WAIVED` 页上限 `<= 2` 页）。
2. **发散期零淘汰汇聚至 `P3-6`**：
   `python .agents/skills/vave-p3-innovation/scripts/p3_pool_aggregator.py --run-dir outputs/audit_trail/<run_id> --p3-input <p3_input.json>`
   - 自动检验所有 `LV-A / LV-B / ELIM / H*` 靶点独立簇自适应覆盖、标出 `overlap_cluster_id` 并计算同零件乘法衰减汇总。
3. **P3 独立质检放行**：必须由**独立只读 QA 子代理**运行 `vave-qa-gatekeeper` 对 `P3` 签发 `gate_report.json (PASS)`（含材料成本方向性、增本扣减、B+C 数据来源及防污染盲审）。
