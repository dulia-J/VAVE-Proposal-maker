# VAVE 全阶段输入 JSON Schema 契约规范 (`P2 ~ P5`)

本规范定义 `vave-proposal-maker` 与各阶段计算脚本严格执行的 JSON 输入契约，配合以下两条编排器指令使用，彻底消除手工拼装字段试错：
- **生成合契约骨架**：`python .agents/skills/vave-proposal-maker/scripts/pipeline_state.py scaffold --run-dir outputs/audit_trail/<run_id> --phase <P2|P3|P4|P5>`
- **提交前 Schema 校验**：`python .agents/skills/vave-proposal-maker/scripts/pipeline_state.py validate-input --phase <P2|P3|P4|P5> --input <path/to/input.json>`

---

## 1. `P2` 输入 Schema（`p2_input.json`）

```json
{
  "p2a": {
    "functions": [
      {
        "fn_id": "F1",
        "fn_name": "动词 + 名词 (功能描述)",
        "l2_sub": "SUB-XXX",
        "why_parent": "F-L1",
        "interface_flow": "IF-01",
        "carrier_part_nos": ["CMP-XXX-01"],
        "safety_reg_flag": "Y|N",
        "test1": "Y|N",
        "test2": "Y|N",
        "test3": "Y|N",
        "is_high_level": false,
        "is_harmful": false,
        "evidence_source": "INPUT:RD-BOM输入表!R9"
      }
    ],
    "interfaces": [{"id": "IF-01", "flow": "A->B", "type": "机械/电/热流", "risk": "..."}]
  },
  "p2b": {
    "arbitration_logs": [{"pair": "F1 vs F2", "round1_values": [3, 2, 0, 2, 2], "range": 3, "resolution": "..."}],
    "experts": [
      {
        "role": "R1-研发(RD)",
        "criteria": "不可替代性",
        "round1_upper_triangle": [[0, 2], [0, 0]],
        "upper_triangle": [[0, 2], [0, 0]]
      }
    ]
  },
  "p2c": {
    "function_worth": {"F1": {"worth_share": 0.25, "worth_basis": "..."}},
    "allocations": [
      {"part_no": "CMP-XXX-01", "rule": "RULE-1|RULE-2|RULE-3|RULE-4", "weights": {"F1": 1.0}, "basis": "..."}
    ]
  },
  "p2d": {
    "routing": [
      {"fn_id": "F1", "fn_name": "...", "node_class": "...", "why_parent": "...", "p3_route": "...", "fmea_s_chain": "F1失效 -> S=9"}
    ]
  }
}
```
- **硬约束**：`p2b.experts` 不得少于 3 席（同专业 `<= 2` 席，跨至少 `3` 学科），矩阵维度须严格等于非高层非有害必要功能数；`RULE-2` 禁设 `base_weights[surface_fn] == 1.0`；`RULE-3` 无 `has_cad_volume_proof + cad_volume_proof_ref` 时必挂 `YS_ESTIMATED_RULE3_RATIO`。

---

## 2. `P3` 输入 Schema（`p3_input.json`）

```json
{
  "pages": {
    "P3-1": {
      "status": "ACTIVE|WAIVED",
      "ammo_pack": {"targets": ["F2"]},
      "reasoning_matrix": [
        {
          "reasoning_id": "FP-R1",
          "target_fn_id": "F2",
          "governing_physics_equation": "...",
          "challenged_legacy_assumption": "...",
          "theoretical_minimum_limit": "..."
        }
      ],
      "ideas": [
        {
          "idea_id": "IDEA-FP-01",
          "source_method": "P3-1 第一性原理",
          "optimization_level": "L1系统架构级|L2跨组件架构级|L3穿透单件级|Ln底层单件级",
          "target_fn_ids": ["F2"],
          "target_part_nos": ["CMP-XXX-01"],
          "source_p2_channel": "LV-A|LV-B|ELIM|H*|HARMFUL|MONITOR|PROTECT",
          "fast_route_ref": "F2 -> P3-1",
          "derived_from_reasoning_id": "FP-R1",
          "bom_feature_anchor": "process=...; material=...",
          "offsetting_cost_risk": "必须明确声明伴随增本与对冲风险",
          "offsetting_cost_pct": 0.0,
          "tooling_b_cny": 0.0,
          "validation_c_cny": 0.0,
          "bc_cost_grade": "ESTIMATED_ENGINEERING|QUOTED_VENDOR|ZERO_INVESTMENT (必填)",
          "bc_cost_source": "B+C正式报价编号/供应商名称或工程类比/零投资工艺依据 (必填)",
          "lead_time_months": 3.0,
          "currency": "CNY|USD|EUR|JPY",
          "description": "...",
          "estimated_saving_pct": 0.03,
          "saving_derivation": "CALC:0.10*CI(CMP-XXX-01) (仅精确件号)",
          "overlap_cluster_id": "STANDALONE|CLUS-XX|MUTEX-XX",
          "evidence_source": "SOP:SOP-I1#2"
        }
      ]
    }
  }
}
```
- **各方法页 `reasoning_matrix` 专属必填键**：
  - **`P3-1`**：`reasoning_id`, `target_fn_id`, `governing_physics_equation`, `challenged_legacy_assumption`, `theoretical_minimum_limit`
  - **`P3-2`**：`reasoning_id`, `triz_tool` (`TRIMMING|TECH_CONTRADICTION|PHYS_SEPARATION`), `target_or_harmful_node`, `trimmed_part_and_new_carrier_or_improving_worsening_params`, `inventive_principle_no_and_name`
  - **`P3-3`**：`reasoning_id`, `dimension`, `baseline_spec`, `benchmark_a_spec`, `benchmark_route_action` (`DIRECT_ADOPT|ADAPT|AVOID`), `teardown_verified` (`bool`)
  - **`P3-4`**：`reasoning_id`, `scan_part_no`, `q1_motion` (`Y|N`), `q2_diff_material` (`Y|N`), `q3_service` (`Y|N`), `q4_reg_boundary` (`Y|N`), `ecrs_action` (`E|C|R|S`), `rationale`
  - **`P3-5`**：`reasoning_id`, `current_spec`, `candidate_spec`, `dict_rate_delta`, `boundary_limits`, `mandatory_dv_pv_gate`
- **豁免页 (`status == "WAIVED"`)**：最多允许 `<= 2` 页；须含 `waiver_reason`（>=10 字）、非空 `checked_against_fast_nodes`，且 `ideas` 为空列表 `[]`。
- **材料切换方向与机理校验**：低单价基材切高单价材料（如铸铁->铝）不得无量化 `offsetting_cost_pct > 0` 与减法/`COST_DELTA` 推导宣称正降本；安全关键件禁用 `#31 多孔` 原理；`P3-4` `ecrs_action=E` 禁用于 `Q1..Q4` 含 `Y` 的件，`C` 禁用于 `q1_motion=Y`。

---

## 3. `P4` 输入 Schema（`p4_input.json`）

```json
{
  "weights": [0.30, 0.25, 0.20, 0.15, 0.10],
  "fx_usd_cny": 6.7695,
  "baseline_summary": "现状基线设计说明",
  "proposal_packages": {
    "PROP-01": {
      "core_content": "人审汇总页可读工程降本方案核心内容（零内部idea_id/簇编号）",
      "risk_and_validation": "关键工程风险与量产前必做验证（可选覆盖默认摘要）",
      "offsetting_summary": "伴随增本与对冲说明"
    }
  },
  "evaluations": [
    {
      "idea_id": "IDEA-FP-01",
      "scores": [4, 4, 4, 4, 5],
      "final_decision": "YES (→PROP-01)|MERGE (→PROP-01)|DROP (淘汰)",
      "proposal_group": "PROP-01 主推方案说明",
      "mutex_group": "",
      "offsetting_cost_risk": "..."
    }
  ],
  "fmea_rows": [
    {
      "fmea_id": "FM-01",
      "fn_id": "F2",
      "carrier": "CMP-XXX-01",
      "linked_idea_ids": ["IDEA-FP-01"],
      "failure_mode": "...",
      "why_chain": "S=7",
      "failure_cause": "...",
      "S": 7,
      "O": 3,
      "D": 4,
      "current_controls": "...",
      "vave_risk_req": "...",
      "related_proposal": "PROP-01",
      "yellow_signs": ["YS_NO_TEST_TRUTH"]
    }
  ]
}
```
- **硬约束**：`weights` 5 项和=1.0；`scores` 须为 5 个 `1..5` 整数且服从客观锚点校核（关联未实测高危 FMEA 禁打风控 `5/5`）；`S` 不得低于 `P2d` Why 链继承严重度。

---

## 4. `P5` 补充输入 Schema（`p5_input.json`，可选）

```json
{
  "fx_usd_cny": 6.7695,
  "independent_reviewer": "非RD独立复核人姓名（host_home_post=RD时必填）",
  "independent_reviewer_dept": "CE|VE|FINANCE|QM",
  "mutex_primary_override": {"MUTEX-01": "PROP-02"},
  "proposals": {
    "PROP-01": {
      "mutex_group": "",
      "tooling_b_cny": 60000.0,
      "validation_c_cny": 20000.0,
      "lead_time_months": 3.0,
      "currency": "CNY"
    }
  }
}
```
