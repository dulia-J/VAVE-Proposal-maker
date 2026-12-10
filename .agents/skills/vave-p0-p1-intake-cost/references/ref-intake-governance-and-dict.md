# P0/P1 输入治理、完整 43 行成本字典与缺口补齐规范（补齐 G1 + G2）

## 1. `RD_输入模版-v4.0.xlsx` 三级必填硬规范（支持 `L1..Ln` 任意深度 BOM）
### 1.1 `RD-BOM输入表` 必填分级
1. **全行必填（`*`，覆盖 `L1..Ln` 所有有效行）**：
   - `bom_level`（整数 `>= 1`）、`module`、`parent_part_no`、`part_no`、`part_name`、`qty_per_parent`（`>0`）、`make_or_buy`（`总成工序 | 子组件 | 子组件工序 | 自制件 | 外购BOP`）、`process_family`、`safety_reg_flag`（`Y` 或 `N`）、`visibility_zone`（非空，如 `A-高可见`/`B-偶见`/`C-隐蔽不可见`）。
2. **自制件必填（`†`，当 `make_or_buy == "自制件"`）**：
   - **全模式必填**：`material_grade`、`unit_net_wt_kg`（`>0`）；
   - **`COST_L1` 豁免估算几何项**：当该行已提供有效实价 `unit_cost_cny > 0` 且 `cost_source` 非空时，P1 直接引用实价，免除对 `surface_area_m2`、`finish_intent`、`thickness_mm`、`hole_count` 及成本字典的估算阻断，并在 P0 记录为 `COST_L1_DIRECT_QUOTE`；
   - **`COST_L2 / COST_L3` 估算必填**：须补齐 `surface_area_m2`（`>=0`）、`finish_intent`（无表面处理填 `"无"`）；若 `process_family` ∈ `{"stamping", "stamping_overmold"}`，须填 `thickness_mm`（`>0`）；`hole_count` 若公开资料未披露允许留空，但**严禁脑补孔数**，系统仅以保守增量 `0` 计算并强制挂载黄签 **`YS_HOLE_COUNT_UNSPECIFIED`**。
3. **条件必填（`‡`）**：
   - 若 `process_family == "welding"`，必填 `weld_count`（`>=0`）；
   - 若填写了 `unit_cost_cny`，则必须同步填写 `cost_source`。

### 1.2 `项目上下文与商业约束卡` 必填校验
以下 7 项必须全部非空（且数值项 `> 0`）：
- `目标主研究对象`
- `VAVE研究边界层 (target_scope_level)`（`L1_FULL` 或 `L2_SINGLE` 开头）
- `预估年产量 Q`（`>0`）
- `剩余生命周期 L`（`>0`）
- `目标单件降本率`（`>0`）
- `允许最长静态回收期`（`>0`）
- `强制法规与冻结硬点`（非空字符串）
- 可选：`总成合同/目标总价`（留空则进入 `COST_L3`；有值则进入 `COST_L2`）。

### 1.3 BOM 树拓扑与枚举校验
- 严禁同一总成或全表出现重复 `part_no`；
- 除 `bom_level == 1` 外，每行 `parent_part_no` 必须在同模块中真实存在且其父级 `bom_level == 当前层级 - 1`（禁层级跳跃、禁孤儿件）；
- 至少存在 1 个 `L1` 总成及有效底层零件。

## 2. 融合跨品类四段式成本字典与零静默兜底规则（补齐 G1）
融合 `VE-V8-实操工作台-v4.1.xlsx` 治理铁律、`cost_calculator_v4.py` 基准字典、NHTSA `DOT HS 811 666` Sec.9.5（p.371–373 钢/铸铁/铝 `$2.56/kg`/镁 `$4.98/kg` × `6.7695 CNY/USD`）及通用高分子/线束/电子工业公开参数，**严禁任何未命中静默兜底**：
- **材料字典（30 类，含碳钢/AHSS/铸铁/铝/镁/塑料复材/铜铝线材）**：在原 9 种与 7 种 NHTSA 钢种外，扩充 `Al-6061 (17.33, 9.50, 0)`、`Al-A356 (18.50, 9.50, 0)`、`Al-ADC12 (18.00, 9.00, 0)`、`Mg-AM60B (33.71, 14.00, 0)`、`Mg-AZ91D (33.71, 14.00, 0)`、`PP (11.50, 0, 0)`、`PP-TD20 (13.50, 0, 0)`、`ABS (15.00, 0, 0)`、`PC-ABS (22.50, 0, 0)`、`PBT-GF30 (24.00, 0, 0)`、`Cu-Wire (68.00, 48.00, 0)`、`Al-Wire (24.00, 12.00, 0)`、`PU-Foam (20.00, 0, 0)`、`Glass-Fiber-SMC (28.00, 0, 0)`。
- **工艺族字典（14 类自制 + 3 类非自制）**：含 `stamping`、`injection`、`stamping_overmold`、`molding`、`die_casting`、`casting`、`machining`、`forging`、`extrusion`、`wire_harness`、`electronic_assy`、`blow_molding`、`foam_molding`、`thermoforming` 及 `bop_std` / `assembly` / `welding`。
- **表面处理费率（18 种，CNY/m²）**：新增 `热镀锌(20.0)`、`镀镍(38.0)`、`阳极氧化(26.0)`、`喷粉(16.0)`、`喷漆(30.0)`、`钝化(10.0)`、`三防漆(24.0)` 等。
- **BOP 词根字典（31 类，CNY/件）**：在原紧固件/电机/开关基础上，扩充 `BAT(180)`、`ECU(120)`、`ECM(135)`、`OBC(145)`、`CLUSTER(160)`、`AUDIO(150)`、`FUSE(28)`、`RELAY(8.5)`、`HARN(35)`、`SENSOR(18)`、`ACTUATOR(22)`、`VALVE(16)`、`PUMP(45)`、`BEARING(12)`、`SEAL(3.2)`、`SPEAKER(15)`、`PCB(32)`、`CALIPER(85)` 等。
- **通用多层子组件组装基准 `assembly_generic`**：当 `L2..L(n-1)` 非叶中间子组件未在专用表列出且未填实价时，按 `assembly(2.20)` / `welding(2.50)` / `wire_harness(3.00)` / `electronic_assy(3.50)` + `0.35×焊点数` 计算，并强制挂载黄签 **`YS_GENERIC_SUBASSY_RATE`**。
- **零兜底硬阻断**：在非实价行模式下，任何自制件的 `material_grade`、`process_family`、`finish_intent` 或 `外购BOP` 字母词边界正则（`(?<![A-Z])KW(?![A-Z])`）未命中字典时，**禁止使用默认值静默估算**，必须直接阻断并列入《缺失数据明细与补充清单》。
- **混合报价模式 `COST_L1_MIXED`**：支持部分叶件有实价、部分无实价的混价 BOM，实价行保豁免、无实价行强检几何与字典，并挂载 `YS_MIXED_QUOTE_PARTIAL_EST`。
- **加工物理参照基准 `process_ref_basis` 与涂装场景 `coating_context_factors`**：公开注册 14 类工艺的标准参照基材加工锚（与铜/镁等高价大宗料价解耦）及 `STANDALONE_RACK (1.0×)` / `BIW_IMMERSION (0.25×)` 系数。

## 3. 任意深度自适应、`--target-assembly` 作用域隔离与 `GATE-03` 防自签规则
- **作用域隔离与拓扑防漏**：优先锁定目标 `--target-assembly` 后仅校验目标子树（允许跨总成共享标准 BOP 件号），严禁非叶 `自制件` 与空 `子组件`；
- 当目标总成 `max_depth >= 3` 时，主分析层锁定 `L2_SUBASSEMBLY_PRIMARY`（`L1 定界 → L2 主分析 → 低 VI 穿透 L3..Ln`），所有叶零件按父链 `cumulative_qty` 累乘并归集至所属主分析 L2 子组件（`top_l2_sub_id`）；
- 当 `max_depth <= 2` 时，自动切换 `L1_TO_L2_LEAF`。
- `GATE-03`：默认优先读取上下文卡 `主持岗位`，次取 CLI `--host-post`（默认 `CE`）；若为 `"RD"`，立即触发 `ANTI_SELF_SIGN_ALERT` 并强制要求独立复核签字。

## 4. 《缺失数据明细与补充清单》输出契约
一旦 P0 检出任一缺失/异常，必须立刻输出 `P0/missing_data_checklist.md`，列齐：
`序号 | 工作表 | 行号 | 模块 | 零部件编号 | 缺失/异常字段 | 必填等级 | 下游影响 | 责任人 | 补充要求`
