# 标准化诚实黄签字典（18 项全覆盖）

凡无实测依据、无供应商定点核价、或属 AI/几何近似推算的中间与最终结论，必须显式保留对应黄签，摘除前严禁宣称闭环：

| 黄签代码 | 含义 | 触发条件 | 禁止宣称 | 适用阶段 | 摘除条件 |
|---|---|---|---|---|---|
| `YS_NO_ACTUAL_COST_CI_ONLY` | 无实价-仅相对占比 | BOM 与上下文卡均无实价（`COST_L3`） | 禁将四段式参考指数宣称为合同单价 | P0 / P1 / P4 / P5 | 填入实价切换 `COST_L1/L2` |
| `YS_MIXED_QUOTE_PARTIAL_EST` | 混价BOM-部分实价与四段式估算混合 | 同总成内部分底层件具备实价、部分缺实价走四段式估算（`COST_L1_MIXED`） | 禁宣称全 BOM 均为供应商定点实价 | P0 / P1 / P4 / P5 | 补齐剩余件实价或核价锚点 |
| `YS_L1_ANCHOR_VARIANCE_UNSPECIFIED` | L1总价锚点差额未拆项 | `COST_L1` 分件实价汇总与 `total_cost_anchor` 存在差额，自动单列 `ASSY-VARIANCE` | 禁宣称装焊/涂装/管理费已完成明细拆解 | P1 / P4 / P5 | 补充总成装焊/涂装 CBD 明细 |
| `YS_ESTIMATED_COST_SPLIT` | 打包实价缺少表面处理拆项 | `COST_L1` 自制件带非 `"无"` 表面处理但打包报价未拆 `finish_cost_cny` | 禁宣称已独立提取该件涂装表面处理费 | P1 / P2c / P4 | 补充供应商 CBD `finish_cost_cny` |
| `YS_NO_CAL_CLOSED` | 成本校准未闭环 | 尚未取得供应商 CBD 报价或定点核价 | 禁宣称已锁定真实合同降本额 | P1 / P3 / P4 / P5 | P7 M4 完成定点核价 |
| `YS_NO_TEST_TRUTH` | 无试验真值闭环 | 碰撞/双85/IP65/10万次耐久未签发试验报告 | 禁宣称零风险量产 | P4 / P5 | P7 M3 试验签发 PASS |
| `YS_RATE_DASH` | 费率隔离占位 | 不在 VE 流程维护 MHR/SG&A/利润率真源 | 禁私设企业管理费率真源 | 全链路 | 架构级永久保留 |
| `YS_AI_PRELIMINARY_SCORE` | AI 预评待人工终裁 | P2b 5席打分或 P4 评分由 AI 依据 SOP 锚点预生成 | 禁宣称已完成人类专家/管理层终裁签字 | P2 / P4 / P5 | 人类专家与 Host 核签 |
| `YS_NO_TEARDOWN_TRUTH` | 无实件拆解测绘真值 | P3-3 对标无实件拆解测绘台账，仅基于公开机理对标 | 禁宣称已实测竞品实件重量/镀层厚度 | P3 / P4 / P5 | 补齐实件拆解测绘台账 |
| `YS_ESTIMATED_RULE3_RATIO` | 无CAD明细近似权重 | P2c `RULE-3` 缺乏细化 CAD 体积/孔特征工时拆解 | 禁宣称功能分摊比例经过精密 CAD 核算 | P2 / P4 | 补齐 CAD 特征/体积明细 |
| `YS_WORTH_UNSPECIFIED` | 未标定 SAVE Worth 最低必要成本 | `P2c` 部分必要功能尚未填报 `worth_share` 与 `worth_basis` | 禁宣称已完成 SAVE 理论最低必要成本核定 | P2c / P2d | 专家补齐各功能理论 Worth 标定 |
| `YS_HOLE_COUNT_UNSPECIFIED` | 冲压孔数未公开按0保守估算 | 冲压自制件在 `COST_L2/L3/MIXED` 模式下未披露 `hole_count`，按 `0` 增量保守测算 | 禁宣称已核算冲孔复杂度加工增量 | P0 / P1 / P4 / P5 | RD/ME 补齐真实 `hole_count` |
| `YS_GENERIC_SUBASSY_RATE` | 多层通用子组件组装费率 | `L2..L(n-1)` 非叶中间子组件未提供实价且不在专用总成字典，按 `assembly_generic` 估算 | 禁宣称已获取精确子组件组装工时实价 | P1 / P4 / P5 | 补充子组件工序实价或 IE 标准工时 |
| `YS_ESTIMATED_BC_INVESTMENT` | B+C投入为工程预估值-待正式核价 | 提案工装/模具(B)或试验验证(C)投入 `>0` 且 `bc_cost_grade != QUOTED_VENDOR` | 禁将工程类比预估 B+C 宣称为供应商/试验室正式合同报价 | P3 / P4 / P5 | 取得供应商 RFQ/模具厂或认可试验室正式报价单并改标 `QUOTED_VENDOR` |
| `YS_UNDECLARED_HOST_POST` | 主持岗位未显式声明(锁定GATE-03) | P0 上下文未声明 `host_home_post`（保持 `None` 禁默认 CE） | 禁跳过独立第三方复核直接放行 `GO` | P0 / P4 / P5 | 在输入上下文显式填报 `host_home_post` 或提供真人工 `GATE-03` 独立复核凭据 |
| `YS_GEOMETRY_PARAM_UNSPECIFIED` | 非冲压件次级几何参数缺省按0测算 | 注塑/压铸/机加/锻造等具备非零 `k_hole`/`k_thick` 系数的工艺缺 `hole_count` 或 `thickness_mm` | 禁宣称已核算精确孔/壁厚复杂度增量 | P1 / P4 / P5 | 补齐真实 `hole_count` 与 `thickness_mm` |
| `YS_COATING_CONTEXT_DEFAULT` | 未显式声明涂装场景按挂具1.0测算 | 存在表面涂装但未显式填报 `coating_context`，按 `STANDALONE_RACK (1.0)` 保守计算 | 禁宣称已按整车/BIW 实际涂装产线分摊系数核定 | P1 / P4 / P5 | 在上下文卡或BOM行显式填报 `coating_context` |
| `YS_FX_RATE_ASSUMED` | 采用默认汇率而非当期核定汇率 | P4/P5 出现美元等外币换算但输入未显式传入 `fx_usd_cny` | 禁宣称已按财务锁汇汇率核算人民币 | P4 / P5 | 在上下文或参数显式传入当期财务锁汇 `fx_usd_cny` |
