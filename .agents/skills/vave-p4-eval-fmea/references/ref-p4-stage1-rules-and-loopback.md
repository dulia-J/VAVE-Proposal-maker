# P4 Stage1 确定性红线库、终裁判定与终版隔离契约（补齐 G9，绑定 SOP-E3）

## 1. 绑定 `SOP-E3` 五维评价权重与 `BASELINE=3.00`
- **冻结权重**：`降本幅度 30%`、`技术风控 25%`、`投资门槛 B+C 20%`、`落地周期 15%`、`DFMA 制造 10%`（权重和严格 `= 100%`）；
- **首行基准锚点**：第 1 行恒定为 `BASELINE = 3.00`（五个维度均为 `3` 分）；
- **1~5 分严格量化锚点**：完全遵循 `SOPs/SOP-E3#2.1`（降本 `<1%/1~1.9%/2~3.4%/3.5~4.9%/≥5%`；投资 `>40万/25~40万/10~24.9万/2~9.9万/<2万`；周期 `>9月/6~9月/4~5.9月/2~3.9月/<2月`），并强制执行 `validate_scoring_anchors`：关联 `S>=9/AP-H/企标强控` 且含 `YS_NO_TEST_TRUTH` 的未实测创意**严禁风控维度打满分 `5/5`**；降本打分严禁与 P3 实际 `estimated_saving_pct` 严重背离。

## 2. `Stage 1` 跨品类确定性拦截规则库（中英双语 + 结构化布尔）
在打分前，对每条创意执行确定性跨品类安全、法规与工程边界审查；命中以下任一条立即判定 `Stage1 = REJECT`，五维评分与加权总分强制置 **`0.00`**，终裁置 **`REJECT (红线否决)`**：
1. **R-SAF-01（安全件无补偿削弱）**：目标零件 `safety_reg_flag == "Y"` 且创意存在减薄壁厚/削弱主承载断面/无等电导缩减线径/削弱绝缘等且无等效结构/电气补偿（含英文 `reduce thickness / thinning / remove rib / weaken cross-section / without reinforcement` 及布尔标记 `uncompensated_safety_thinning=True`）；
2. **R-HPT-01（冻结硬点与包络边界破坏）**：修改 `项目上下文与商业约束卡` 中冻结安装硬点、域控/装配定位硬点或导致包络超界/运动干涉（含英文 `move/relocate/shift/remove hardpoint / mounting point / envelope violation` 及布尔标记 `frozen_hardpoint_violation / envelope_interference`）；
3. **R-REG-01（跨品类强制法规/底线违背）**：违反 `GB15086` / `GB15083` / `ECE` / `FMVSS` / `IIHS` / `NCAP` / `ISO 26262` / `EMC` / `UL94` / 上下文卡指定标准、或破坏防尘防水（`IP65/IP67/IP6K9K`）/阻燃/耐压绝缘/热管理防热失控等强制质量底线（含英文 `skip/waive/bypass/violate ...` 及布尔标记 `regulation_violation=True`）；
4. **R-EXP-01（显式门禁标记）**：创意明确标记 `stage1_override == "REJECT"`。

## 3. 四态终裁判定与互斥管理
- **`REJECT (红线否决)`**：未过 `Stage 1` 硬门禁 → 仅保留于 `outputs/audit_trail/<run_id>/P4/` 过程审计，**严禁进入 `outputs/final/`**；
- **`YES (→PROP-xx)`**：`Stage1=PASS` 且 `加权总分 >= 3.50`，作为主推或互斥备选提案核心条目进入终版合并表；
- **`MERGE (→PROP-xx)`**：`Stage1=PASS`，与同源核心提案共享同一物理改造包（即使单项降幅得分 `<3.50` 也可因协同收益并入 `PROP-xx`），进入终版合并表；
- **`DROP (淘汰)`**：`Stage1=PASS` 但 `加权总分 < 3.50` 且投资/风险/一致性劣于主选方案 → **隔离保留于 `outputs/audit_trail/<run_id>/P4/` 过程审计，终版不予收录**。

## 4. 三轨 AIAG-VDA FAST-FMEA 基线规则与 `outputs/final/` 合并输出契约
- FMEA 每行严重度 `S` 必须严格 `>= P2d` Why 链继承的 `S=<val>`（严禁安全降级），并支持显式主键 `linked_idea_ids`（回退必须零件/功能交集非空）；
- 三轨门禁完全解耦：`RPN = S × O × D`（传统参考 `>=70` 高亮）+ **官方 AIAG-VDA 2019 `AP ∈ {H, M, L}`** + **企标安全强控 `SAFETY-HOLD(S>=9&O>=2)`**（例：`S=9,O=2,D=3` 为 `官方AP-M｜企标强控(S≥9&O≥2)`，综合等级 `H`）；未获 DV/PV 试验签发前必须挂载 `YS_NO_TEST_TRUTH`（或未核价挂 `YS_NO_CAL_CLOSED`）；
- `outputs/final/` 下直接输出成对标准命名文件 `YYYYMMDD_<零部件名称>_v<X.Y>.(xlsx|md)`（同日同零部件自动递增版本如 `v1.0 → v1.1`），`final_manifest.json` 归档于 `outputs/audit_trail/<run_id>/P4/`；
- 终版工作簿采用 **3-Sheet 双视图结构** 且全篇统一人民币 `CNY` 口径（原美元表达自动按 `fx_usd_cny=6.7695` 换算并附原币种说明）：
  - Sheet 1 `"提案包(PROP)决策汇总与双轨ROI表"`：按 `PROP-xx` 聚合、互斥消歧 (`PRIMARY` vs `HOLD_BACKUP`) 与双轨 ROI 摘要；
  - Sheet 2 `"入围降本提案与风险控制合并表"` 为 **27 列合并结构（`A~AA`）**：`A~V`（22 列）合并原 `§A` 建议入围提案评价（严格剔除 `REJECT`/`DROP`/`<3.50 YES`/无主提案锚点 `MERGE`，终版零 `(暂缓/淘汰)`）+ BOM 自动递归 `组件层级路径 (L1→L2→L3→...)` + `§B` 对应 FAST-FMEA 风险控制字段 + 溯源与黄签；`W~AA`（23~27 列）追加 `优化层级`、`预估降幅%`、`单车降本(CNY)`、`互斥组/Hold状态`、`伴随增本对冲风险`；**终版中 `REJECT`、`DROP` 与 `(暂缓/淘汰)` 行数均为 `0`**；
  - Sheet 3 `"溯源与诚实黄签台账"`。
