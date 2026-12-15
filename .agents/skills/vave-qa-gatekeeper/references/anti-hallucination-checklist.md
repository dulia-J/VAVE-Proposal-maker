# 独立质检与防幻觉逐阶段语义审查清单 (`vave-qa-gatekeeper`)

本清单由第三层独立质检 Skill 在只读隔离视角下执行，仅依据**原始输入表、43 行成本字典、SOPs/ 及落盘 `audit_trail/` 工件**进行交叉审校：

## P0 审查红线
- 是否存在任何被静默填充默认值的空缺单元格（如擅自填 `0.05kg`、默认牌号、默认表面处理）？
- `项目上下文与商业约束卡` 的年量 `Q`、周期 `L`、目标降本率、最长回收期、强制硬红线是否全部真实存在且未被篡改？
- 字典未命中项是否严格阻断（而非静默套用 `15.0` 或 `0.50`）？

## P1 审查红线
- `COST_L3` 模式下是否出现任何编造的人民币单价或合同降本金额？
- L2 子组件行是否只计组装费、严禁重复计入材料费？
- 表面处理费是否已独立拆出供 `P2c` `RULE-2` 引用？每行是否有合法 `evidence_source`？
- `QA-P1-10` 从 `P0/input_snapshot.json` 与 43 行成本字典独立重算全部四段式费用 (`mat/proc/finish/bop`) 与直接报价是否 100% 吻合？
- 非冲压可选几何参数缺省时或未声明涂装场景时，是否诚实传递 `YS_GEOMETRY_PARAM_UNSPECIFIED` / `YS_COATING_CONTEXT_DEFAULT` 至告警与黄签清单？

## P2 审查红线
- `P2a` 功能是否全部真实映射至 `P1` 零件？是否存在无物理载体的凭空功能？
- `P2b` 5 席打分是否依据 `SOP-E4` 独立专业判据？是否明确挂有 `YS_AI_PRELIMINARY_SCORE`？极差 `>=3` 配对是否经过事实澄清仲裁而非“和稀泥直接平均”？
- `P2c` 含表面处理的零件是否 100% 严格采用 `RULE-2`（`min(0.95, finish_cost/est_index)`）？`RULE-3` 近似分配是否附带物理依据并贴 `YS_ESTIMATED_RULE3_RATIO`？

## P3 审查红线
- `P3-3` 在无实件拆解测绘台账时，是否严禁编造实测重量/尺寸/报价并已贴 `YS_NO_TEARDOWN_TRUTH`？
- 所有创意的 `target_part_nos` 是否 100% 精确存在于 `P1` BOM（禁子串模糊匹配）？`estimated_saving_pct` 是否有可复算的 `saving_derivation`？
- 所有创意是否显式申报 `bc_cost_grade` 与 `bc_cost_source`（禁静默默认填值）？高单价材料切换是否提供量化增本对冲 `offsetting_cost_pct > 0`？
- 安全关键件是否严禁套用 `#31 多孔` 原理？`P3-4 DFMA/ECRS` 是否与 Q1~Q4 冲突？`WAIVED` 页是否 `<= 2`？
- `P3-6` 是否保留全部 5 页创意（`0` 淘汰），且所有低价值/冗余/有害靶点按归一化互斥族 `MUTEX-<FAMILY>` 计独立簇覆盖达标？

## P4 与终版隔离审查红线
- 所有违反安全法规/动态上下文硬点/无实质CAE与等刚度补偿减薄安全件的反面方案是否 100% 拦为 `Stage1=REJECT` 且评分置 `0`？
- 冻结权重是否严格锁定 `[0.30, 0.25, 0.20, 0.15, 0.10]`？全 5 维得分是否符合收紧客观锚点（降本 ±1 档、未实测高危风控上限 `3/5`、Track A 动态回收期投资分、周期 ±1 档、DFMA 增工序限分）？
- FMEA 严重度 `S` 是否与 `P2d` Why 链一致？是否同步核定修正版 AIAG-VDA 2019 `AP (H/M/L)`？未测方案是否全部挂载 `YS_NO_TEST_TRUTH` 且 `S>=9` 时严禁 `O/D` 同时压低至 `<=2`？
- `outputs/final/` 是否直接存放 `YYYYMMDD_<零部件名称>_v<X.Y>.(xlsx|md)`，采用 **2-Sheet 严格隔离结构**：Sheet 1 `降本提案汇总（人审页）` 12 列（`提案包编号`, `对应组件/子总成名称`, `对应零部件名称`, ..., `专家评审意见`, `备注`，零过程编码/分数/RPN/状态字段，表头高 >= 28pt）、Sheet 2 `全量过程与证据溯源页` 29 列（通过唯一 `提案包编号` 与 Sheet 1 1:1 关联），**100% 不含任何 `REJECT` / `DROP` 行**，目录内零 `.json`/零子目录/零过程杂件？
- 预估 B+C 投入是否严格区分 `QUOTED_VENDOR` / `ESTIMATED_ENGINEERING` / `ZERO_INVESTMENT`，并在 `备注` 列与黄签（`YS_ESTIMATED_BC_INVESTMENT`）显式披露数据属性与来源？
- P5 终裁完成后是否已通过 `sync_final_deliverables_with_p5` 将权威 ROI 与决策同步回写 `outputs/final/`，并通过 `QA-P5-06` 对回写后 Sheet 1 数值、净降幅、B+C、零 `P4_PREVIEW_PENDING_P5` 及防污染全面重检？
- `GATE-03` 在 `RD` 或未声明主持人岗时，是否严格要求非占位符/非 AI 外部复核人与 `approval_ref + approval_timestamp`，且在存在假设黄签时严禁放行无条件 `GO`（上限 `CONDITIONAL_GO`）？

## 全链路防污染、子代理盲审与独立验签红线（`QA-P0-06 ~ QA-P5-06`）
- 生产级验收必须由独立只读 QA 子代理（`verifier_mode = INDEPENDENT_SUBAGENT`）执行 `qa_gate_runner.py` 并输出 `<phase>/qa_blind_review.md`，严禁生产代理自审放行或篡改 `outputs/audit_trail/baseline_hashes.json` 锁定的 8 个基线资产。
- 是否严格阻断读取 `outputs/final/` 历史终版与跨 `run_id` 历史过程文件（含 `P0` 入口、`pipeline_state init` 与下游阶段）？
- 上游 `gate_report.json` 绑定的 `input_sha256`、`upstream_input_hashes`、`final_deliverable_hashes` 与 `artifact_hashes` 是否非空、覆盖全部必需工件并 100% 匹配磁盘工件（严禁空哈希映射 `{}`、自签占位符或熔断强行覆盖绕过）？
- 产物正文与表格中是否零混入历史示例件号（外置清单 [historical_fingerprints.json](../references/historical_fingerprints.json)），且同类零件分析时是否零抄袭示例专属几何/工艺特征词？
