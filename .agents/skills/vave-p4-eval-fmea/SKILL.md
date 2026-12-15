---
name: vave-p4-eval-fmea
description: >-
  Executes Phase 4 two-stage proposal evaluation (Stage 1 safety/hardpoint redline
  interception and 5D weighted scoring against BASELINE=3.00), FAST-FMEA baseline
  generation, and strict non-REJECT final export to outputs/final/. Use after P3 passes its QA gate.
---

# P4 基准对照评价、红线拦截与 FAST-FMEA 交付 (`vave-p4-eval-fmea`)

## 入口前置守卫与防污染规则
- 若独立调用时缺少合法 RD `.xlsx` 输入或上游 `outputs/audit_trail/<run_id>/P3/`（`P3` 门禁 `PASS` 且哈希校验通过），立即停止且不建目录，并按 [vave-proposal-maker](../vave-proposal-maker/SKILL.md) 返回《VAVE Skill 操作指引》。
- **防污染与理论升级**：`p4_input` 必须位于当前 `run_dir` 内；Stage 1 红线覆盖中英双语全品类表达与结构化布尔标记（动态解析上下文卡标准/硬点，安全件减薄需实质等效结构与 CAE/校核证明）；强制校全 5 维收紧客观评分锚点（降本 ±1 档、未实测高危风控上限 `3/5`、Track A 动态回收期投资分、周期分、DFMA 增工序限分，冻结权重严格 `[0.30,0.25,0.20,0.15,0.10]`）；FMEA 采用 **AIAG-VDA AP (`H/M/L`, 含改善前/后 `pre/post_sod`) + RPN 双轨门禁**，`S>=9` 未实测禁将 `O/D` 均压至 `<=2`；外币自动换算为 `CNY`（仅实际使用未核实外币汇率时挂 `YS_FX_RATE_ASSUMED`）。

## 渐进式参考规范
- Stage1 红线规则库、四态终裁与终版隔离契约：[ref-p4-stage1-rules-and-loopback.md](./references/ref-p4-stage1-rules-and-loopback.md)
- 基准 SOP：[SOP-E3](../../../SOPs/SOP-E3-方案五维评价FMEA与三账ROI门禁标准.md)

## 可执行脚本
- P4 评价与终版隔离导出脚本：[p4_evaluator_exporter.py](./scripts/p4_evaluator_exporter.py)

## 执行步骤
1. **构建 P4 评价与 FMEA 输入 JSON**：
   - 严格依据 `SOP-E3#2.1` 五维量化区间打分（1~5 分），冻结权重 `[30%, 25%, 20%, 15%, 10%]`，首行设 `BASELINE=3.00`；
   - 显式给出 `YES/MERGE/DROP` 归属及互斥组标注（含 `Hold` 预案）；
   - 构建关联 FAST-FMEA 行（严重度 `S` 严格引自 `P2d` Why 链，未测项目必挂 `YS_NO_TEST_TRUTH`）。
2. **执行 Stage1 硬门禁拦截与合并导出**：
   `python .agents/skills/vave-p4-eval-fmea/scripts/p4_evaluator_exporter.py --run-dir outputs/audit_trail/<run_id> --p4-input <p4_input.json> --final-dir outputs/final [--fx-usd-cny 6.7695]`
   - 所有 `Stage1=REJECT`（计 `0.00` 分）与 `DROP` 淘汰方案仅存于 `outputs/audit_trail/<run_id>/P4/`；
   - 从 `P0/input_snapshot.json` 自动递归解析 `L1→L2→L3→...` 完整组件层级路径与提案对应组件/零部件名称，将结果导出为 **2-Sheet 人审/溯源严格分离终版工作簿**（Sheet 1 `降本提案汇总（人审页）` 12 列 `A~L` 含 `对应组件/子总成名称`/`对应零部件名称`/`专家评审意见`/`备注`，严禁非人审过程码；Sheet 2 `全量过程与证据溯源页` 29 列 `A~AC` 含打分/组件路径/FMEA/黄签/CALC/B+C 来源与嵌入式 `§C` 台账，两页通过唯一 `提案包编号` 1:1 关联）及双段隔离同名 `.md`，按 `YYYYMMDD_<零部件名称>_v<X.Y>.(xlsx|md)` 直接落盘至 `outputs/final/`，`final_manifest.json` 归档于 `outputs/audit_trail/<run_id>/P4/`。
3. **P4 独立质检放行**：必须由**独立只读 QA 子代理**运行 `vave-qa-gatekeeper` 对 `P4` 与 `outputs/final/` 执行零 `REJECT/DROP`、冻结权重锁定、组件层级溯源、2-Sheet 人审 12 列+溯源 29 列、统一 CNY 口径 (`QA-P4-13`)、全 5 维客观评分锚点 (`QA-P4-14`)、人审页纯洁性/1:1关联/B+C数据来源 (`QA-P4-15~17`) 与物理隔离验收。
