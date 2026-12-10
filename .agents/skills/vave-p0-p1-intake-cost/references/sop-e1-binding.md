# SOP-E1 绑定与 P1 四段式成本基线执行规范

本 Skill 在 P0/P1 阶段严格绑定工作区基准 [SOP-E1-成本检出与四段式估算标准.md](../../../../SOPs/SOP-E1-成本检出与四段式估算标准.md)，核心执行规则如下：

1. **四级自适应防编造成本模式**：
   - `COST_L1`：全部底层零件提供实价 `unit_cost_cny` → 采信实价×`cumulative_qty`，保留实价工序行并核对 `total_cost_anchor` 差额（单列 `PROC-*-ASSY-VARIANCE` 并挂 `YS_L1_ANCHOR_VARIANCE_UNSPECIFIED`）；若有可选 CBD 分项则回填 `mat/proc/finish`，否则标注表面处理件挂 `YS_ESTIMATED_COST_SPLIT`；
   - `COST_L1_MIXED`：部分底层零件提供实价、部分缺实价 → 实价行直采、无实价行走四段式估算后统一归一化求 `ci_share`，强制挂 `YS_MIXED_QUOTE_PARTIAL_EST` 与 `YS_NO_CAL_CLOSED`；
   - `COST_L2`：仅提供总成合同/目标总价锚 → 先运行四段式引擎求得守恒占比 `ci_share`（`Σci_share = 100%`），再按 `total_anchor × ci_share` 拆分各行生效金额，挂 `YS_NO_CAL_CLOSED`；
   - `COST_L3`：无单价且无总价锚 → **严禁编造人民币合同价**！`effective_cost_cny` 必须为 `null`，仅输出相对占比 `ci_share` 与参考指数 `est_index`，并强制挂 `YS_NO_ACTUAL_COST_CI_ONLY` + `YS_NO_CAL_CLOSED`。
2. **四段式特征因子计算公式（工艺物理驱动解耦版）**：
   - ① 材料费：`gross_wt = (unit_net_wt_kg × cumulative_qty) / η`，`mat_cost = gross_wt × p_mat - (gross_wt - net_wt_tot) × p_scrap`；
   - ② 解耦动态加工费：`holes_eff` 分段平滑递减且 `k_hole_inc <= 0.45`，`proc_cost = gross_wt × process_ref_basis[proc] × k_dyn + cumulative_qty × base_cycle_fee`（可选叠加 `tooling_cost_cny/(Q×L)`），彻底与铜/镁大宗料价解耦；
   - ③ 表面/装饰处理费：若与 L1 同属批涂装家族（电泳/喷粉/喷漆/磷化/阳极氧化）则归并总成去重行（BIW 整车电泳乘 `0.25×`）；否则 `finish_cost = surface_area_m2 × cumulative_qty × finish_rate`，**独立保留为 `finish_cost`（对应 `P1!Q` 列）直供 `P2c` `RULE-2` 活公式使用**；
   - ④ BOP/组装工序费：BOP 按字母词边界匹配字典 `unit_price × cumulative_qty`；多层 BOM 中 `L2..L(n-1)` 子组件行动态标 `L{lvl}组装工序`（**仅计组装费**）；L1 统一按通用装焊/EOL 基准核算（清除历史特判）。
3. **逐行溯源**：每行成本输出均必须记录 `evidence_source`（如 `DICT:materials.PA66-GF30; DICT:finish.激光蚀刻Logo` 或 `INPUT:RD-BOM输入表!P9`）。
