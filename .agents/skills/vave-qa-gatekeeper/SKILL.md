---
name: vave-qa-gatekeeper
description: >-
  Independent third-layer QA and anti-hallucination gatekeeper that audits disk
  artifacts in outputs/audit_trail/ and outputs/final/ against baseline inputs,
  the 43-row cost dictionary, and SOP rules, issuing PASS/FAIL/BLOCKED gate_report.json.
  Use at every phase boundary (P0-P4) before advancing downstream.
---

# 独立质检与防幻觉门禁层 (`vave-qa-gatekeeper`)

## 入口前置守卫与防污染职责
- 若独立调用时未指定有效 `--run-dir`（无对应阶段 `outputs/audit_trail/<run_id>/` 工件）或缺少合法 RD `.xlsx` 输入，立即停止且不建目录，并按 [vave-orchestrator](../vave-orchestrator/SKILL.md) 返回《VAVE Skill 操作指引》。
- **单向只读门禁与防污染扫查**：每阶段签发 `PASS` 自动绑定 `input_sha256` 与 `artifact_hashes`，截断未验签或被篡改草稿；在 `P2~P4` 主动扫描并拦截历史件号、SOP 示例专属术语与跨 `run_id` 路径泄露。

## 职责边界（独立只读第三方）
本 Skill 严禁参与业务计算或创意生成，仅以独立只读视角校验磁盘产物与基准真源的一致性，切断“自审自批”与上下文污染。

## 渐进式参考清单
- 逐阶段防幻觉语义审查红线：[anti-hallucination-checklist.md](./references/anti-hallucination-checklist.md)
- 15 项标准化诚实黄签字典：[yellow-sign-registry.md](./references/yellow-sign-registry.md)

## 可执行校验器
- 确定性全阶段门禁校验器：[qa_gate_runner.py](./scripts/qa_gate_runner.py)
- 独立裁决规格与 Schema 校验模块（零跨 Skill 业务代码导入）：[qa_independent_specs.py](./scripts/qa_independent_specs.py)

## 执行步骤
1. **单阶段出口验签（P0~P5 每步结束必跑）**：
   `python .agents/skills/vave-qa-gatekeeper/scripts/qa_gate_runner.py --phase <P0|P1|P2|P3|P4|P5> --run-dir outputs/audit_trail/<run_id> [--final-dir outputs/final]`
2. **全链路回归验签**：
   `python .agents/skills/vave-qa-gatekeeper/scripts/qa_gate_runner.py --phase ALL --run-dir outputs/audit_trail/<run_id> --final-dir outputs/final`
3. **核心机算与终版门禁项**：含 `QA-P0-06`（输入快照与 `L1` 目标/成本模式核验）、`QA-P1-08/09`（多层级 `cumulative_qty` 累乘与四段式成本独立重算）、`QA-P2-06`（`RULE-3` CAD 体积证明锚点校验）、`QA-P3-07/09`（`CALC:` 安全 AST 机算与 `PROTECT` 高价值通道保护）、`QA-P4-04/06/10/12~17`（`Why S` 强制继承、三轨官方 AIAG-VDA AP+企标强控、2-Sheet 人审 12 列+溯源 29 列、`.xlsx`/`.md` 零 `(暂缓/淘汰)` 独立直读校验、统一 CNY、评分锚点、人审纯洁性/1:1关联/B+C数据来源核实），以及 `QA-P5-01~06`（Track A/B 防编造 ROI、`MUTEX-*` 互斥消歧与同件乘法衰减、`TARGET_GAP_REPORT`、`GATE-03` 防自签及终版权威回写校验）。
4. **语义审计补核**：逐项对照 `anti-hallucination-checklist.md` 与 `yellow-sign-registry.md` 核验所有非数值结论的物理合理性与黄签完整性，未满足则维持 `FAIL` 退回重写（最多 2 次）。
