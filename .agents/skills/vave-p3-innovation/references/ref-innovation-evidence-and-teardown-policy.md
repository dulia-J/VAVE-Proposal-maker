# P3 五维创新证据溯源、降幅算式与无实件拆解防幻觉规范（补齐 G7）

## 1. 绑定 `SOP-I1 ~ SOP-I5` 强制要求
- 5 个方法论独立分析页（`P3-1` 第一性原理、`P3-2` TRIZ 矛盾与裁剪、`P3-3` 竞品拆解对标、`P3-4` DFMA 四问与 ECRS、`P3-5` 材工切换与 BOP 平台化），每页必须包含：
  - `§A` 上游弹药包（绑定 `P2c/P2d` 低 VI 靶点、接口与硬红线）；
  - `§B` 本方法论专属结构化推理 Schema（`list[dict]` 强校验，含唯一 `reasoning_id`；`P3-2` 校验 TRIZ 40 原理号与名称一致；彻底禁止 1~2 句口号字符串）；
  - `§C` 标准化创意输出（活跃页 `>= 1` 条，若当前产品不适用某方法论允许合法提交 `status: "WAIVED"` + `waiver_reason` + `checked_against_fast_nodes`；严禁生产池混入 `REJECT-TEST` 废案）。
- **四级硬因果血缘与 `Anti-Phantom-Feature`**：每条创意必须绑定 `source_p2_channel`、`fast_route_ref`、`derived_from_reasoning_id`、`bom_feature_anchor`、`offsetting_cost_risk` 与真实 P2c 零件-功能非零交集；严禁虚构上游 BOM 不存在的涂镀/织物/焊点或跨品类强挂工艺。

## 2. 无实件拆解防编造规范（针对 `SOP-I3` 缺口 G7）
- 若用户未提供实件拆解测绘台账/实验室报告，严禁在 `P3-3` 编造“实测竞品 A 某件重 XX g / 某厂实际报价 XX 元”等伪实测数据！
- 必须仅基于**公开行业典型架构机理与可公开验证的工艺路线差异**（如：标准轴端电机平台化 vs 专用轴端、卡扣 vs 超声焊、嵌件注塑 vs 分体焊接）开展参数化路线对比；
- 必须显式挂载黄签 **`YS_NO_TEARDOWN_TRUTH`**，并在 `evidence_source` 标注 `SOP:SOP-I3#2` 或 `RESEARCH:ref-innovation-evidence-and-teardown-policy#2`。

## 3. 预估降幅% 数学溯源规则（禁止拍脑袋写降幅）
每条创意的 `estimated_saving_pct` 必须附带 `saving_derivation` 公式字符串，且严格锚定 `P1` 的组件 `ci_share`（或 `finish_cost` 占比）：
- 例 1（彻底取消零件/工序）：`saving_derivation = "CALC:100% * CI(ACT-BRKT + SCR + SUB-ACT_assy)"`；
- 例 2（工艺替代按字典单价差比折算）：`saving_derivation = "CALC:RULE2_finish_share(44.1%) * (1 - 28/165) * CI(BUSBAR)"`；
- 例 3（平台统采/材料利用率提升区间估算）：须明确基数 `CI_part` 与工程降幅系数，并统一挂载黄签 **`YS_NO_CAL_CLOSED`**（未获供应商定点核价前禁宣称锁定合同降本额）。
- 所有 `target_part_nos` 必须 100% 存在于 `P1` 真实 BOM 中，严禁虚构零件编号。
