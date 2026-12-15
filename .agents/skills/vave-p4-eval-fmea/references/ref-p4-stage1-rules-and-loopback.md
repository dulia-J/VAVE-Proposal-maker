# P4 Stage1 确定性红线库、终裁判定与终版隔离契约（补齐 G9，绑定 SOP-E3）

## 1. 绑定 `SOP-E3` 五维评价权重与 `BASELINE=3.00`
- **冻结权重**：`降本幅度 30%`、`技术风控 25%`、`投资门槛 B+C 20%`、`落地周期 15%`、`DFMA 制造 10%`（权重和严格 `= 100%`）；
- **首行基准锚点**：第 1 行恒定为 `BASELINE = 3.00`（五个维度均为 `3` 分）；
- **1~5 分严格量化锚点**：完全遵循 `SOPs/SOP-E3#2.1`，并强制执行全 5 维收紧版 `validate_scoring_anchors`（冻结权重严格锁定 `[0.30, 0.25, 0.20, 0.15, 0.10]`）：
  1) 降本维度与 `SOP-E3#2.1` 分档偏差严格 `<= ±1` 档；
  2) 关联未实测高危 FMEA（`S>=9` / `AP=H` / 企标强控-H 且含 `YS_NO_TEST_TRUTH`）时，风控维度最高允许 **`3/5`**（`>=4/5` 阻断）；
  3) 投资维度在 Track A 下按单项 B+C 相对 `max_payback_months` 静态回收期动态分档校核（`<= ±1` 档），Track B 下禁止高投虚打 `5/5`；
  4) 周期维度按 `lead_time_months` 客观分档（`<=1.5/<=3/<=6/<=9/>9` 月，`<= ±1` 档）；
  5) DFMA 维度在新增工序/零件且无少件合并时严禁打 `5/5`。

## 2. `Stage 1` 跨品类确定性拦截规则库（中英双语 + 结构化布尔）
在打分前，对每条创意执行确定性跨品类安全、法规与工程边界审查；命中以下任一条立即判定 `Stage1 = REJECT`，五维评分与加权总分强制置 **`0.00`**，终裁置 **`REJECT (红线否决)`**：
1. **R-SAF-01（安全件无补偿削弱）**：目标零件 `safety_reg_flag == "Y"` 且创意存在减薄壁厚/削弱主承载断面/无等电导缩减线径/削弱绝缘等且无实质等效结构补强与 CAE/校核证明（含英文 `reduce thickness / thinning / remove rib / weaken cross-section` 及布尔标记 `uncompensated_safety_thinning=True`）；
2. **R-HPT-01（冻结硬点与包络边界破坏）**：动态匹配上下文卡中的螺栓格局/冻结硬点及机械干涉表述（含 `frozen_hardpoint_violation / envelope_interference`）；
3. **R-REG-01（跨品类强制法规/底线违背）**：动态提取上下文卡声明的强制标准号（`GB/T | GB | ECE | FMVSS | ISO | CISPR | UL | SAE | QC/T`）及通用防尘防水/阻燃/绝缘/热失控/主防腐安全底线（禁止硬编码单一品类规则，含 `regulation_violation=True`）；
4. **R-EXP-01（显式门禁标记）**：创意明确标记 `stage1_override == "REJECT"`。

## 3. 四态终裁判定与互斥管理
- **`REJECT (红线否决)`**：未过 `Stage 1` 硬门禁 → 仅保留于 `outputs/audit_trail/<run_id>/P4/` 过程审计，**严禁进入 `outputs/final/`**；
- **`YES (→PROP-xx)`**：`Stage1=PASS` 且 `加权总分 >= 3.50`，作为主推或互斥备选提案核心条目进入终版合并表；
- **`MERGE (→PROP-xx)`**：`Stage1=PASS`，与同源核心提案共享同一物理改造包（即使单项降幅得分 `<3.50` 也可因协同收益并入 `PROP-xx`），进入终版合并表；
- **`DROP (淘汰)`**：`Stage1=PASS` 但 `加权总分 < 3.50` 且投资/风险/一致性劣于主选方案 → **隔离保留于 `outputs/audit_trail/<run_id>/P4/` 过程审计，终版不予收录**。

## 4. 三轨 AIAG-VDA FAST-FMEA 基线规则与 `outputs/final/` 合并输出契约
- FMEA 每行严重度 `S` 必须严格 `>= P2d` Why 链继承的 `S=<val>`（严禁安全降级），并支持显式主键 `linked_idea_ids`（严禁吞错跳过 `link_fmeas_for_idea` 校验）；记录改善前/后 `pre_sod/post_sod` 与 `pre_ap/post_ap`，未实测（含 `YS_NO_TEST_TRUTH`）时严禁下调 `post_O/post_D`，且 `S>=9` 未实测时严禁将 `O/D` 同时压低至 `<=2`；
- 三轨门禁完全解耦：`RPN = S × O × D`（传统参考 `>=70` 高亮）+ **官方 AIAG-VDA 2019 `AP ∈ {H, M, L}`**（含 `S∈[9,10],O∈[6,7],D=1 -> H` 与 `S∈[5,6],O∈[6,7],D∈[7,10] -> H`）+ **企标安全强控 `SAFETY-HOLD(S>=9&O>=2)`**；未获 DV/PV 试验签发前默认强制挂载 `YS_NO_TEST_TRUTH`；
- `outputs/final/` 下直接输出成对标准命名文件 `YYYYMMDD_<零部件名称>_v<X.Y>.(xlsx|md)`，`final_manifest.json` 归档于 `outputs/audit_trail/<run_id>/P4/`；
- 终版工作簿采用 **2-Sheet 人审/溯源严格分离结构** 且全篇统一人民币 `CNY` 口径（幂等换算无残留 `* 汇率`，仅实际使用未锁定外币汇率时挂 `YS_FX_RATE_ASSUMED`）：
  - Sheet 1 `"降本提案汇总（人审页）"`：纯 **12 列人审表 (`A~L`)**（`提案包编号`, `对应组件/子总成名称`, `对应零部件名称`, `降本方案核心内容`, `预估降本幅度(%)`, `预计单车降本(CNY)`, `预估B+C投入(CNY)`, `预计实施周期(月)`, `主要工程风险与落地必做验证`, `伴随增本与对冲说明`, `专家评审意见`, `备注`），严禁 `idea_id`/组合选择状态/入围状态等过程码，提示 `YS_AI_PRELIMINARY_SCORE` 与同零件乘法衰减；
  - Sheet 2 `"全量过程与证据溯源页"`：**29 列全量溯源表 (`A~AC`)** 合并评价打分 + BOM 组件层级路径 (`L1→L2→L3→...`) + 关联 FMEA + 证据溯源 + 诚实黄签 + `CALC:` 算式 + B+C 来源分级，并在末尾嵌入 `§C` 溯源与黄签台账；通过唯一 `提案包编号` 与 Sheet 1 一一关联，**`REJECT`、`DROP` 与 `(暂缓/淘汰)` 行数恒为 `0`**。
