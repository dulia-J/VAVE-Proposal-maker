# P5 双轨防编造 ROI 核算、`MUTEX-*` 消歧与 `GATE-03` 门禁规范

## 1. 互斥提案组 (`MUTEX-*`) 消歧与组合去重规则

1. **互斥识别来源**：
   - `P4/p4_merged_shortlist.json` 行内 `mutex_group` 字段；或
   - 关联 `P3-6` 创意 `overlap_cluster_id` 中以 `MUTEX-` 开头的前缀簇号（按同互斥族 `MUTEX-<FAMILY>` 归一化）；或
   - `p5_input.json` 中显式声明的 `proposals[PROP-xx].mutex_group`。
2. **唯一主推原则**：
   - 同一 `mutex_group` 内仅允许 **1 个** 提案标为 `PRIMARY_SELECTED`（`included_in_portfolio = true`）：
     1. 若 `p5_input.json` 指定了 `mutex_primary_override[mutex_group]`，校验组存在且成员合法后以人工裁决为准（非法覆盖立即报错 `INVALID_MUTEX_OVERRIDE`）；
     2. 否则选取主 `YES` 加权总分最高者（相同分数按 `proposal_net_saving_pct`、`proposal_code` 字典序稳定选择）。
   - 同组其余入围提案统一置为 `HOLD_BACKUP`（`included_in_portfolio = false`）：保留在备选档案，**严禁计入组合净降幅、单车降本与 B+C 总投入**。
   - 簇内 B+C 去重严格采用顺序无关 `max(B)` / `max(C)` 与保守数据等级归并；严禁 `p5_input.json` 将 P3 已有正 B+C 投资静默覆盖清零（`P5_BC_ZERO_OVERRIDE_BLOCKED`）。
3. **同零件精确归因与乘法衰减 (`ISS-VAVE-06` & `V3-T06`)**：
   - 仅取 `PRIMARY_SELECTED` 提案包含的 P3 原池创意（缺失 `idea_id` 立即阻断 `P5_MISSING_P3_IDEA`），多目标零件创意优先从 `CALC:` 公式解析各分件贡献占比，禁止跨件均值平摊；对同一物理零件跨独立簇应用乘法衰减：
     $$r_{\text{net,part}} = 1 - \prod_k \left(1 - \min(1,\; r_{k,\text{part}})\right)$$
     $$S_{\text{portfolio}} = \sum_{\text{part}} r_{\text{net,part}} \cdot CI_{\text{part}}$$
   - 保证恒有 $S_{\text{portfolio}} \le \sum S_{\text{linear}}$ 且任何单件降幅永不超过其本身成本占比 $CI_{\text{part}}$。

---

## 2. 双轨防编造 ROI 决策体系

### Track A：`COST_L1 / COST_L1_MIXED / COST_L2`（具备真实或锚点人民币基线）
- **基线单价** $C_0$：`p1_cost_baseline.json["total_anchor_cny"]`（若为空则退回 `est_index_sum`）。
- **A 账收益**：
  - 单车净降本：$\Delta C_{\text{unit}} = C_0 \cdot S_{\text{portfolio}}$
  - 年化毛降本：$A_{\text{annual}} = \Delta C_{\text{unit}} \cdot Q$
  - 有效剩余生命周期：$L_{\text{eff}} = \max(0,\; L - \max(\text{lead\_time\_months}) / 12)$
  - 生命周期有效净降本与净收益：$A_{\text{life}} = A_{\text{annual}} \cdot L_{\text{eff}}$，$N_{\text{life}} = A_{\text{life}} - (B + C)$（同时保留未扣周期毛值供审计）
- **静态回收期敏感性与 B+C 超支压测（月）**：
  - 基准情景（`1.00×`）：$PB_{100} = \dfrac{B + C}{1.00 \cdot A_{\text{annual}} / 12}$
  - 保守情景（`0.85×`）：$PB_{85} = \dfrac{B + C}{0.85 \cdot A_{\text{annual}} / 12}$
  - 悲观情景（`0.70×`）：$PB_{70} = \dfrac{B + C}{0.70 \cdot A_{\text{annual}} / 12}$
  - 投资超支 +30% 压测（`1.30× B+C`）：$PB_{\text{BC130}} = \dfrac{1.30 \cdot (B + C)}{1.00 \cdot A_{\text{annual}} / 12}$
  - （附 `SOP-E3#2.3` 极压情景 `0.48×`：`60% 年量 × 80% 单件降本` 供敏感性参考，及各提案包独立 ROI 排序 `roi_rank`）
- **门禁判定**：
  - 若 **$PB_{100} > \text{max\_payback\_months}$ 或 $PB_{70} > \text{max\_payback\_months}$**（或年化降本 $\le 0$），强制标记 `loop_03_triggered = true` 并给出 `decision = "LOOP-03_TRIGGERED"`，交由编排器按 `LOOP-03` 退回 P4 优化高投入组合；
  - 若仅存在未实测/未核价/预估投资/AI 初评/外币假设等任一诚实黄签，最高允许签发 `CONDITIONAL_GO`，严禁绕过签发无条件 `GO`。

### Track B：`COST_L3`（无真实人民币基线，强制防编造轨）
- **严格零编造禁令**：`baseline_unit_cost_cny`、`unit_saving_cny`、`annual_saving_a_cny`、`lifecycle_saving_a_cny`、`net_lifecycle_value_cny` 及全部 `payback_months` **必须保持 `None`**，并强制留存黄签 `YS_NO_ACTUAL_COST_CI_ONLY`。
- **盈亏平衡总成基准单价门槛**：
  $$P_{\text{breakeven}} = \frac{\sum_{\text{PRIMARY}} (B + C)}{S_{\text{portfolio}} \cdot Q \cdot (\text{max\_payback\_months} / 12)}$$
  > 工程物理含义：当采购核实总成真实采购单价 $\ge P_{\text{breakeven}}$ 时，组合在 `1.00×` 基准兑现率下的静态回收期必然满足 `<= max_payback_months`；否则项目投资无法在规定期限内回本。

---

## 3. 目标缺口诚实报告 (`TARGET_GAP_REPORT`) & `GATE-03`

- **`TARGET_GAP_REPORT`**：当 $S_{\text{portfolio}} < \text{target\_saving\_rate}$ 时，绝不允许修改系数或把 `HOLD_BACKUP` 强行并入凑数，必须生成 `P5/target_gap_report.md`，量化当前可达成降幅、缺口百分点以及待评审的外部工程授权（如：放宽次要冻结硬点、合并平台件量、或分阶段导入）。
- **`GATE-03` 防自签门禁（Fail-Closed）**：依据 `P0/p0_inspection.json["host_home_post"]`，若主持部门为 `"RD"` 或未声明 (`None`/`UNDECLARED`)，必须提供真实非 `"RD"` 独立复核人（非 `TODO`/非 AI）+ 非 `"RD"` 部门 + 外部批复凭据 **`approval_ref` + `approval_timestamp`** 方可进入 `CONDITIONAL_GO / TARGET_GAP_REPORT` 放行通道，否则默认挂起为 `HOLD_GATE_03` 并激活黄签 `YS_GATE03_RD_SELF_SIGN_HOLD`。
