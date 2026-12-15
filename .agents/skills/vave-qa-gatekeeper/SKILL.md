---
name: vave-qa-gatekeeper
description: >-
  Independent third-layer QA and anti-hallucination gatekeeper that audits disk
  artifacts in outputs/audit_trail/ and outputs/final/ against baseline inputs,
  the 43-row cost dictionary, and SOP rules, issuing PASS/FAIL/BLOCKED gate_report.json.
  Use at every phase boundary (P0-P5) in an isolated read-only subagent before advancing downstream.
---

# 独立质检与防幻觉门禁层 (`vave-qa-gatekeeper`)

## 入口前置守卫与防污染职责
- 若独立调用时未指定有效 `--run-dir`（无对应阶段 `outputs/audit_trail/<run_id>/` 工件）或缺少合法 RD `.xlsx` 输入，立即停止且不建目录，并按 [vave-proposal-maker](../vave-proposal-maker/SKILL.md) 返回《VAVE Skill 操作指引》。
- **单向只读门禁与防污染扫查**：每阶段签发 `PASS` 自动绑定 `input_sha256` 与 `artifact_hashes`，截断未验签或被篡改草稿；在 `P2~P4` 主动扫描并拦截历史件号、SOP 示例专属术语与跨 `run_id` 路径泄露。

## 职责边界（独立只读子代理 + 人机分工边界）
- 本 Skill 严禁由刚生成业务输入（`p2..p5_input.json`）的生产主代理在同一上下文内“自审自批”；标准流水线中须通过 `invoke_subagent` 启动**全新只读隔离上下文**，仅读取磁盘工件、`RD` 源输入、成本字典与 `SOPs/` 执行独立重算、8 项基准锁核验与盲审语义清单，并签发 `gate_report.json (verifier_mode="INDEPENDENT_SUBAGENT")` 与 `qa_blind_review.md`。
- **与真人类复核的分工边界**：独立子代理全自动承担 P0~P5 数学重算、防污染与机理/锚点盲审（不因程序性自检中断中间流程）；真人类专家仅负责 `GATE-03` 独立复核（`host_home_post=RD` 或未声明）、目标缺口/熔断超限裁决、终版 Sheet 1 `专家评审意见` 与量产前核价/DV 试验签字闭环。

## 渐进式参考清单
- 逐阶段防幻觉语义审查红线：[anti-hallucination-checklist.md](./references/anti-hallucination-checklist.md)
- 18 项标准化诚实黄签字典：[yellow-sign-registry.md](./references/yellow-sign-registry.md)

## 可执行校验器
- 确定性全阶段门禁校验器：[qa_gate_runner.py](./scripts/qa_gate_runner.py)
- 独立裁决规格与 Schema 校验模块（零跨 Skill 业务代码导入）：[qa_independent_specs.py](./scripts/qa_independent_specs.py)

## 执行步骤
1. **单阶段出口验签（由独立只读 QA 子代理执行 `--verifier-mode INDEPENDENT_SUBAGENT`）**：
   `python .agents/skills/vave-qa-gatekeeper/scripts/qa_gate_runner.py --phase <P0|P1|P2|P3|P4|P5> --run-dir outputs/audit_trail/<run_id> [--final-dir outputs/final] --verifier-mode INDEPENDENT_SUBAGENT`
2. **全链路回归验签**：
   `python .agents/skills/vave-qa-gatekeeper/scripts/qa_gate_runner.py --phase ALL --run-dir outputs/audit_trail/<run_id> --final-dir outputs/final --verifier-mode INDEPENDENT_SUBAGENT`
3. **核心机算与终版门禁项**：含 `QA-P0-06`（源 `.xlsx` 重算与目标/宿主岗位/上下文核验）、`QA-P1-08/09`（多层级 `cumulative_qty`、全叶子件覆盖与四段式成本真独立重算）、`QA-P2-01~10`（ORG 门禁、`P2b` 矩阵/环路/极差/FI、`RULE-2`/`RULE-3`/VI/田中/通道与 `P2d` 一致性独立重算）、`QA-P3-01~09`（并集清零、`CALC:` AST 机算、材料方向性、`PROTECT` 高价值通道与 B+C 来源）、`QA-P4-01~17`（冻结权重锁定、`Why S` 强制继承、官方 AIAG-VDA AP+企标强控、2-Sheet 人审 12 列+溯源 29 列、`.xlsx`/`.md` 零 `(暂缓/淘汰)`、统一 CNY、全 5 维动态评分锚点、人审纯洁性/1:1关联/B+C数据来源核实），以及 `QA-P5-01~06`（Track A/B 防编造 ROI、`MUTEX-*` 互斥消歧与同件精准分摊、`TARGET_GAP_REPORT`、`GATE-03` 真实外部审批凭据防自签及终版回写后全量数值与污染重检）。
4. **盲审语义补核**：独立只读 QA 子代理逐项对照 `anti-hallucination-checklist.md` 与 `yellow-sign-registry.md` 审查物理合理性、材料方向、FMEA 串案与黄签完整性，写入 `<phase>/qa_blind_review.md`，未满足则签发 `FAIL` 退回重写（最多 2 次，超限硬熔断）。
