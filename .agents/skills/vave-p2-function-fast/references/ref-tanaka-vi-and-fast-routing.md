# P2c 田中双曲线、VI 通道阈值、RULE-1~4 与 FAST 路由规范（补齐 G5 + G6）

## 1. `RULE-1 ~ RULE-4` 客观组件-功能成本分配（对齐 `SOP-E4`）
1. **`RULE-1`（单一功能 100% 直归）**：只服务单一 L2 功能的标准件/专用件，直接 `100%` 归属该功能；
2. **`RULE-2`（表面/装饰处理费活公式与禁自循环）**：凡带独立表面/装饰处理费（`P1 finish_cost > 0`）的复合自制件，**必须动态计算** `surface_share = min(0.95, finish_cost / est_index)` 归属表面/防护/冗余功能，剩余 `1 - surface_share` 再按基体物理特征权重分配；**严禁 `base_weights[surface_fn] >= 1.0` 自循环恒等式**（必须拆出独立表面功能或修正基体分配），允许合理设置 `0 < base_weights[surface_fn] < 1.0` 的基体防护叠加权重；
3. **`RULE-3`（物理几何/孔位特征权重）**：无独立表面费的多功能复合件，按 CAD 特征数/质量/体积比分配，必须在 `basis` 写明特征依据；若输入缺少细化 CAD 体积/特征拆解明细，**必须显式挂载黄签 `YS_ESTIMATED_RULE3_RATIO`**；
4. **`RULE-4`（产线工步节拍占比）**：L2 组装与 L1 EOL 工序按工步/测试时间占比分配。

## 2. 双口径 VI、田中双曲线与作战通道阈值（补齐 G5）
- **组件功能指数与价值系数**：
  $$FI_{part} = \sum_{f \in \text{必要池}} \left(\frac{CI_{part} \cdot w_{part,f}}{CI_{func,f}} \cdot FI_{avg,f}\right), \quad VI_{part} = \frac{FI_{part}}{CI_{part}}$$
  L2 子组件汇总：`CI_sub = Σ CI_part`、`FI_sub = Σ FI_part`、`VI_sub = FI_sub / CI_sub`（若 `VI_sub < 0.85` 标为【低 VI 主攻 L2 子组件】）。
- **田中双曲线判定区（默认参数 `tanaka_2s = 0.02`，支持按需标定并写入 `p2c_value_matrix.json`）**：
  - 依据田中法最合适区域方程 $|CI_{\text{nec}}^2 - FI_{\text{avg}}^2| \le 2S$，`tanaka_metric = CI_nec^2 - FI_avg^2`；
  - `tanaka_metric > +tanaka_2s` → `下界外(成本过剩!)`；
  - `tanaka_metric < -tanaka_2s` → `上界外(核心保护)`；
  - `abs(tanaka_metric) <= tanaka_2s` → `最合适区域内`。
- **SAVE `Worth` 标定与 `VI > 5.0` 失配预警**：支持在 `P2c` 为必要功能标定 `worth_share` 与 `worth_basis`，自动计算价值缺口 `cost_gap = ci_nec - worth_share`（未标定挂 `YS_WORTH_UNSPECIFIED`）；任何功能 `VI_func > 5.0` 必须附 `extreme_vi_justification`，否则触发 `QA-P2-10` 阻断；
- **2 层 BOM 组件级诊断**：当 `max_depth <= 2` 时，`l2_diagnosis` 自动按底层物理零件输出升序 `VI_part` 诊断排行（严禁退化为单行 `100%/1.0`）。
  - `ELIM`：已剥离冗余池功能（`FI_avg = 0`）；
  - `LV-A`：`VI_func < 0.75`（极低价值主攻靶点）；
  - `LV-B`：`0.75 <= VI_func < 1.00`（次低价值优化靶点）；
  - `MONITOR`：`1.00 <= VI_func <= 1.25`（常规监控）；
  - `PROTECT`：`VI_func > 1.25`（高价值安全/核心保护）。

## 3. `Why-How-When` FAST 逻辑校核与路由映射（补齐 G6）
- **结构校核**：每个基本/必要功能须具备有效 `why_parent`（向上溯源至 `F-H`）和 `how_carrier`（向下落至 BOM 物理件）；`When` 伴随衍生节点（如 `F6` 防腐、`H1/H2` 副作用）与 `ELIM` 冗余孤岛须显式标出；
- **标准路由映射**：
  - `ELIM` 冗余孤岛 → `P3-4 DFMA/ECRS (E-取消)` / `P3-5`；
  - `H1 / H2` 有害副作用 → `P3-2 TRIZ 矛盾与裁剪`；
  - `LV-A / LV-B` 衍生或重复结构 → `P3-1 第一性原理` / `P3-2 TRIZ` / `P3-3 竞品对标` / `P3-5 材工平台化`；
  - `PROTECT` 安全核心件 → 仅允许 `P3-1/P3-4` 工艺良率/非主拉区排样微调（严禁无补偿减薄）。
- **FAST Why → FMEA 严重度 `S` 传递标尺**：
  - 直击强制碰撞法规底线 `F-H`（如 `F1`、`F2/F5` 关键位置触发）→ `S = 9`；
  - 主功能/跨 L2 核心接口丧失或高低温卡滞（如 `H2` 卡滞）→ `S = 8`；
  - 高防护 IP65 失效 / 信号漂移 → `S = 7`；
  - 电动响应/声学 NVH `H1` 超标 → `S = 6`；
  - 隐蔽区冗余取消（`F7`）→ `S = 1`。
