---
name: vave-p2-function-fast
description: >-
  Executes Phase 2 VAVE function definition (4-question tree), 5-discipline 0-4
  cross-domain scoring with range arbitration and cycle checks, RULE-1 through RULE-4
  objective cost allocation, dual-level VI/Tanaka diagnostics, and Cost-FAST routing.
  Use after P1 passes its QA gate.
---

# P2 功能分级、5人评分、双口径 VI 与 Cost-FAST (`vave-p2-function-fast`)

## 入口前置守卫与防污染规则
- 若独立调用时缺少合法 RD `.xlsx` 输入或上游 `outputs/audit_trail/<run_id>/P1/`（`P1` 门禁 `PASS` 且哈希校验通过），立即停止且不建目录，并按 [vave-proposal-maker](../vave-proposal-maker/SKILL.md) 返回《VAVE Skill 操作指引》。
- **防污染与去过拟合**：`p2_input` 必须位于当前 `run_dir` 内（禁跨 `run_id` / 禁读 `outputs/final/`）；严禁混入 SOP 示例功能名或历史件号；高安全纯结构或电控件无纯多余功能时允许 `ELIM = 0`。

## 渐进式参考规范
- 通用动宾功能提取、AI 预评分边界与传递环算法：[ref-function-extraction-and-scoring-math.md](./references/ref-function-extraction-and-scoring-math.md)
- 田中双曲线、VI 作战阈值、`RULE-1~4` 与 FAST 路由规范：[ref-tanaka-vi-and-fast-routing.md](./references/ref-tanaka-vi-and-fast-routing.md)
- 基准 SOP：[SOP-E2](../../../SOPs/SOP-E2-三层功能分级FAST与5人评分标准.md) ｜ [SOP-E4](../../../SOPs/SOP-E4-多专业客观打分标准与组件功能成本分配规范.md)

## 可执行脚本
- P2 数学与 FAST 生成引擎：[p2_value_math.py](./scripts/p2_value_math.py)

## 执行步骤
1. **构建结构化 P2 输入 JSON**：
   - `P2a`：从 `P1` 真实零件与工序提取标准动宾功能、`L2↔L2` 横向接口流（3层BOM）及有害副作用，100% 覆盖 `P1` 零件；严禁将 `safety_reg_flag=Y` 标为不必要；
   - `P2b`：严格依据 `SOP-E4` 五大专业独立锚点构建 5 席 `R1~R5` 上三角 `0-4` 矩阵，记录极差 `>=3` 事实仲裁过程并收敛至 `<=2`，挂载 `YS_AI_PRELIMINARY_SCORE`；
   - `P2c`：表面处理件必须使用 `RULE-2`（由脚本动态按 `P1` `finish_cost/est_index` 导出），`RULE-3` 缺乏 CAD 体积依据时挂载 `YS_ESTIMATED_RULE3_RATIO`；
   - `P2d`：建出 `Why-How-When` FAST 结构、`P3-1~P3-5` 剪断路由与 `Why → FMEA S` 映射链。
2. **执行数学运算与守恒生成**：
   `python .agents/skills/vave-p2-function-fast/scripts/p2_value_math.py --run-dir outputs/audit_trail/<run_id> --p2-input <p2_input.json>`
3. **P2 独立质检放行**：必须由**独立只读 QA 子代理**运行 `vave-qa-gatekeeper` 对 `P2` 进行 ORG 门禁、互补误差 `=0`、传递环 `=0`、`RULE-2/3` 活公式与双池守恒 `=100%` 的独立重算及盲审验签。
