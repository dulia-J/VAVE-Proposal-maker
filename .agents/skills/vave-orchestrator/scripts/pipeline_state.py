# -*- coding: utf-8 -*-
"""
VAVE Orchestrator 状态机与产物物理隔离管理脚本。
- 初始化 outputs/audit_trail/<run_id>/P0..P5/ 与终版隔离路径登记
- 校验阶段前置门禁锁（P(k) 解锁要求 P(k-1)/gate_report.json status == PASS）
- 管理重试上限（P0=0, P1-P5=2）、自动化回环归档与熔断（LOOP-01/02/03=1）
- 生成 P2/P3/P4/P5 结构化 JSON 输入骨架（scaffold）
"""

from __future__ import annotations

import argparse
import json
import os
import shutil
import sys
from datetime import datetime, timezone
from typing import Dict, Any, List, Optional

P0_SCRIPT_DIR = os.path.abspath(
    os.path.join(os.path.dirname(__file__), "..", "..", "vave-p0-p1-intake-cost", "scripts")
)
QA_SCRIPT_DIR = os.path.abspath(
    os.path.join(os.path.dirname(__file__), "..", "..", "vave-qa-gatekeeper", "scripts")
)
for _d in (P0_SCRIPT_DIR, QA_SCRIPT_DIR):
    if _d not in sys.path:
        sys.path.insert(0, _d)
from p0_input_validator import format_usage_guide, preflight_check_input
from contamination_guard import (
    compute_file_sha256,
    verify_run_path_isolation,
    verify_upstream_gate_integrity,
)
from qa_independent_specs import validate_phase_input_schema

PHASES = ["P0", "P1", "P2", "P3", "P4", "P5"]
MAX_RETRIES = {"P0": 0, "P1": 2, "P2": 2, "P3": 2, "P4": 2, "P5": 2}
MAX_LOOPS = {"LOOP-01": 1, "LOOP-02": 1, "LOOP-03": 1}
LOOP_TARGETS = {"LOOP-01": "P1", "LOOP-02": "P3", "LOOP-03": "P4"}


def now_iso() -> str:
    return datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")


def state_path(run_dir: str) -> str:
    return os.path.join(run_dir, "pipeline_state.json")


def init_run(run_dir: str, final_dir: str, input_xlsx: str) -> Dict[str, Any]:
    for ph in PHASES:
        os.makedirs(os.path.join(run_dir, ph), exist_ok=True)
    # Do NOT pre-create final_dir until P4 passes, keeping empty runs clean; record path only.
    state = {
        "run_id": os.path.basename(os.path.normpath(run_dir)),
        "input_xlsx": os.path.abspath(input_xlsx),
        "input_sha256": compute_file_sha256(input_xlsx),
        "run_dir": os.path.abspath(run_dir),
        "final_dir": os.path.abspath(final_dir),
        "created_at": now_iso(),
        "updated_at": now_iso(),
        "current_phase": "P0",
        "status": "INITIALIZED",
        "phase_status": {ph: "PENDING" for ph in PHASES},
        "retry_counts": {ph: 0 for ph in PHASES},
        "loop_counts": {k: 0 for k in MAX_LOOPS},
        "history": [],
    }
    with open(state_path(run_dir), "w", encoding="utf-8") as fp:
        json.dump(state, fp, ensure_ascii=False, indent=2)
    return state


def load_state(run_dir: str) -> Dict[str, Any]:
    sp = state_path(run_dir)
    if not os.path.exists(sp):
        raise FileNotFoundError(f"Missing pipeline_state.json in {run_dir}")
    try:
        with open(sp, "r", encoding="utf-8") as fp:
            st = json.load(fp)
    except json.JSONDecodeError as exc:
        raise ValueError(f"CORRUPT_PIPELINE_STATE: pipeline_state.json JSON 损坏 ({exc})") from exc
    if not isinstance(st, dict):
        raise ValueError("CORRUPT_PIPELINE_STATE: pipeline_state.json 根节点必须为 JSON 对象")
    for req_k in ("phase_status", "retry_counts", "loop_counts", "history"):
        if req_k not in st:
            raise ValueError(f"CORRUPT_PIPELINE_STATE: pipeline_state.json 缺少必填状态键 '{req_k}'，严禁静默清零重置")
    ps = st["phase_status"]
    rc = st["retry_counts"]
    lc = st["loop_counts"]
    if not isinstance(ps, dict) or not isinstance(rc, dict) or not isinstance(lc, dict) or not isinstance(st["history"], list):
        raise ValueError("CORRUPT_PIPELINE_STATE: phase_status/retry_counts/loop_counts/history 类型损坏")
    for ph in PHASES:
        if ph not in ps or ph not in rc:
            raise ValueError(f"CORRUPT_PIPELINE_STATE: 缺少阶段 '{ph}' 的状态或计数记录，严禁静默归零")
    for lk in MAX_LOOPS:
        if lk not in lc:
            raise ValueError(f"CORRUPT_PIPELINE_STATE: 缺少回环 '{lk}' 计数记录，严禁静默归零")
    return st


def save_state(run_dir: str, state: Dict[str, Any]) -> None:
    state["updated_at"] = now_iso()
    with open(state_path(run_dir), "w", encoding="utf-8") as fp:
        json.dump(state, fp, ensure_ascii=False, indent=2)


def _archive_timestamp() -> str:
    return datetime.now().strftime("%Y%m%dT%H%M%S_%f")[:21]


def trigger_loopback(run_dir: str, loop_id: str, reason: str) -> Dict[str, Any]:
    """
    触发并执行自动化回环：
    - LOOP-01 -> P1（归档并重置 P1..P5）
    - LOOP-02 -> P3（归档并重置 P3..P5）
    - LOOP-03 -> P4（归档并重置 P4..P5）
    若已超过 MAX_LOOPS[loop_id]，立即触发 LOOP_CIRCUIT_BREAKER 熔断并抛出 RuntimeError。
    """
    if loop_id not in LOOP_TARGETS:
        raise ValueError(f"Invalid loop id: {loop_id}")
    state = load_state(run_dir)
    used = int(state["loop_counts"].get(loop_id, 0))
    limit = MAX_LOOPS[loop_id]
    if used >= limit:
        state["status"] = "LOOP_CIRCUIT_BREAKER"
        state["history"].append({
            "ts": now_iso(),
            "event": "LOOP_CIRCUIT_BREAKER",
            "loop_id": loop_id,
            "reason": reason,
            "attempt": used + 1,
            "max_loops": limit,
        })
        save_state(run_dir, state)
        raise RuntimeError(
            f"LOOP_CIRCUIT_BREAKER: {loop_id} 已达最大允许回环次数 ({used}/{limit})，禁止无限回环，必须移交人工裁决！"
        )

    attempt = used + 1
    target_phase = LOOP_TARGETS[loop_id]
    reset_phases = PHASES[PHASES.index(target_phase):]
    archive_dir = os.path.join(
        run_dir, "_loopback_history", f"{loop_id}_attempt{attempt}_{_archive_timestamp()}"
    )
    os.makedirs(archive_dir, exist_ok=True)

    archived_phases: List[str] = []
    removed_gates: List[str] = []
    for ph in reset_phases:
        ph_dir = os.path.join(run_dir, ph)
        if os.path.isdir(ph_dir):
            shutil.copytree(ph_dir, os.path.join(archive_dir, ph), dirs_exist_ok=True)
            archived_phases.append(ph)
            gate_p = os.path.join(ph_dir, "gate_report.json")
            if os.path.isfile(gate_p):
                os.remove(gate_p)
                removed_gates.append(f"{ph}/gate_report.json")
        else:
            os.makedirs(ph_dir, exist_ok=True)
        state["phase_status"][ph] = "PENDING"
        state["retry_counts"][ph] = 0

    state["loop_counts"][loop_id] = attempt
    state["current_phase"] = target_phase
    state["status"] = f"LOOPBACK_{loop_id}"
    state["history"].append({
        "ts": now_iso(),
        "event": "LOOPBACK_EXECUTED",
        "loop_id": loop_id,
        "attempt": attempt,
        "target_phase": target_phase,
        "reset_phases": reset_phases,
        "archive_dir": os.path.abspath(archive_dir),
        "removed_gates": removed_gates,
        "reason": reason,
    })
    save_state(run_dir, state)
    return {
        "status": state["status"],
        "loop_id": loop_id,
        "attempt": attempt,
        "target_phase": target_phase,
        "reset_phases": reset_phases,
        "archive_dir": os.path.abspath(archive_dir),
        "removed_gates": removed_gates,
    }


def _read_json(path: str) -> Dict[str, Any]:
    if not os.path.isfile(path):
        raise FileNotFoundError(f"Missing required upstream file for scaffold: {path}")
    with open(path, "r", encoding="utf-8") as fp:
        return json.load(fp)


def generate_scaffold(run_dir: str, phase: str, output_path: Optional[str] = None) -> str:
    """根据已产出的上游真实 JSON 工件自动生成 P2/P3/P4/P5 合法输入 JSON 骨架。"""
    if phase not in ("P2", "P3", "P4", "P5"):
        raise ValueError(f"Scaffold only supports P2/P3/P4/P5, got {phase}")

    out_p = output_path or os.path.join(run_dir, phase, f"_{phase.lower()}_input_scaffold.json")
    os.makedirs(os.path.dirname(os.path.abspath(out_p)), exist_ok=True)

    p0 = _read_json(os.path.join(run_dir, "P0", "p0_inspection.json"))
    p1 = _read_json(os.path.join(run_dir, "P1", "p1_cost_baseline.json"))

    if phase == "P2":
        l2_subs = list(p1.get("l2_summary", {}).keys()) or [p1["assembly_part_no"]]
        lines = p1.get("lines", [])
        use_leaf_buckets = len(l2_subs) < 2 and len(lines) >= 2
        groups: List[tuple[str, List[str], str]] = []
        if use_leaf_buckets:
            for ln in lines:
                groups.append((ln.get("l2_sub_id") or p1["assembly_part_no"], [ln["part_no"]], ln.get("safety_reg_flag", "N")))
        else:
            safety_by_sub: Dict[str, str] = {}
            carriers_by_sub: Dict[str, List[str]] = {}
            for ln in lines:
                sid = ln.get("l2_sub_id") or p1["assembly_part_no"]
                carriers_by_sub.setdefault(sid, []).append(ln["part_no"])
                if ln.get("safety_reg_flag") == "Y":
                    safety_by_sub[sid] = "Y"
            for sid in l2_subs:
                groups.append((sid, carriers_by_sub.get(sid, [sid]), safety_by_sub.get(sid, "N")))

        functions = []
        alloc_weights: Dict[str, Dict[str, float]] = {}
        fast_routing = []
        fn_for_part: Dict[str, str] = {}
        for idx, (sid, c_parts, sflag) in enumerate(groups, start=1):
            fid = f"F{idx}"
            functions.append({
                "fn_id": fid,
                "fn_name": f"实现 + {sid} 所属功能",
                "l2_sub": sid,
                "why_parent": "F-L1" if idx > 1 else "客户/法规总成目标",
                "interface_flow": f"IF-{idx:02d}",
                "carrier_part_nos": c_parts,
                "safety_reg_flag": sflag,
                "test1": "Y" if idx == 1 else "N",
                "test2": "Y",
                "test3": "N",
                "is_high_level": False,
                "is_harmful": False,
                "evidence_source": f"INPUT:{c_parts[0]}",
            })
            for pno in c_parts:
                fn_for_part[pno] = fid
            fast_routing.append({
                "fn_id": fid,
                "fn_name": f"实现 + {sid} 所属功能",
                "node_class": "① 主基本功能" if idx == 1 else "② 辅助功能",
                "why_parent": "F-L1" if idx > 1 else "FH",
                "p3_route": "P3-1 / P3-2",
                "fmea_s_chain": f"Why: {fid} 失效导致{'安全/法规S>=9风险(S=9)' if sflag == 'Y' else '性能衰减(S=6)'}",
            })

        allocations = []
        for ln in lines:
            pno = ln["part_no"]
            fid = fn_for_part.get(pno, functions[0]["fn_id"])
            allocations.append({
                "part_no": pno,
                "rule": "RULE-1",
                "weights": {fid: 1.0},
                "basis": f"{pno}->{fid}",
            })

        n_fn = len(functions)
        neutral_mat = [[(0 if i == j else 2) for j in range(n_fn)] for i in range(n_fn)]
        fn_worth = {
            f["fn_id"]: {"worth_share": round(1.0 / max(n_fn, 1), 4), "worth_basis": f"TODO_标定 {f['fn_id']} 最低必要功能成本Worth"}
            for f in functions
        }
        scaffold_obj = {
            "_meta": {"phase": "P2", "assembly_part_no": p1["assembly_part_no"], "note": "Fill TODO fields before running p2_value_math.py"},
            "_hints": {
                "elim_why_parent": "若某辅助功能拟标记为 ELIM 淘汰，或设 why_parent 为空值/指向跨件整合逻辑；建议至少保留关键载体件功能并在 P3 TRIZ 中标明 #1..#40 原理编号",
                "rule_2_and_3": "若零件跨多项功能需用 RULE-2(特征面积/重量比例)或 RULE-3(技术可测性能比例)分摊，禁止无依据均分",
                "min_clusters": "若叶子件 > 8 且目标功能非 ELIM，P3 需产出 >=2 个互斥优化簇/子组件覆盖",
            },
            "p2a": {
                "functions": functions,
                "interfaces": [{"id": "IF-01", "flow": "TODO_子组件能量/信息/材料流", "type": "机械/电/流体", "risk": "TODO"}],
            },
            "p2b": {
                "arbitration_logs": [],
                "experts": [
                    {"role": r, "criteria": cr, "round1_upper_triangle": neutral_mat, "upper_triangle": neutral_mat}
                    for r, cr in (
                        ("R1-研发(RD)", "不可替代性"),
                        ("R2-工艺(ME)", "制造与防错"),
                        ("R3-质法(QE)", "安全法规等级"),
                        ("R4-成本(CE)", "降本可行性"),
                        ("R5-市场(Sales)", "客户感知"),
                    )
                ],
            },
            "p2c": {
                "function_worth": fn_worth,
                "allocations": allocations,
            },
            "p2d": {
                "routing": fast_routing,
            },
        }

    elif phase == "P3":
        p2a = _read_json(os.path.join(run_dir, "P2", "p2a_functions.json"))
        p2c = _read_json(os.path.join(run_dir, "P2", "p2c_value_matrix.json"))
        targets = [
            d["fn_id"] for d in p2c.get("function_diagnosis", [])
            if d.get("channel") in ("LV-A", "LV-B", "ELIM", "H*")
        ] + list(p2a.get("harmful_ids", []))
        ch_map = {d["fn_id"]: d.get("channel", "LV-A") for d in p2c.get("function_diagnosis", [])}
        non_high = [f["fn_id"] for f in p2a.get("functions", []) if not f.get("is_high_level")]
        t0 = targets[0] if targets else (non_high[0] if non_high else "F1")
        p0_line = p1["lines"][0]["part_no"] if p1.get("lines") else p1["assembly_part_no"]
        ci_0 = float(p1["lines"][0]["ci_share"]) if p1.get("lines") else 0.1
        ch0 = "H*" if t0 in set(p2a.get("harmful_ids", [])) else ch_map.get(t0, "LV-A")

        def _mk_idea(iid: str, smethod: str, rid: str, opt: str) -> Dict[str, Any]:
            item: Dict[str, Any] = {
                "idea_id": iid,
                "source_method": smethod,
                "optimization_level": opt,
                "target_fn_ids": [t0],
                "target_part_nos": [p0_line],
                "source_p2_channel": ch0,
                "fast_route_ref": f"{t0} -> {smethod}",
                "derived_from_reasoning_id": rid,
                "bom_feature_anchor": f"part={p0_line}",
                "offsetting_cost_risk": "TODO_核对伴随增本与对冲风险",
                "description": f"TODO_结合 {p0_line} 实件约束填写方案",
                "estimated_saving_pct": round(0.1 * ci_0, 4),
                "saving_derivation": f"CALC:0.1*CI({p0_line})",
                "overlap_cluster_id": "STANDALONE",
                "tooling_b_cny": 0.0,
                "validation_c_cny": 0.0,
                "bc_cost_grade": "ESTIMATED_ENGINEERING",
                "bc_cost_source": "TODO_填写B+C正式报价编号/供应商或工程估算依据(0投入填ZERO_INVESTMENT)",
                "lead_time_months": 3.0,
                "currency": "CNY",
                "evidence_source": f"INPUT:{p0_line}",
            }
            if ch0 == "PROTECT":
                item["action_type"] = "process_efficiency"
                item["functional_equivalence_proof"] = "TODO_保持承压/安全规格100%等效证明"
            return item

        scaffold_obj = {
            "_meta": {
                "phase": "P3",
                "assembly_part_no": p1["assembly_part_no"],
                "required_targets": targets,
                "target_channels": ch_map,
            },
            "pages": {
                "P3-1": {
                    "status": "ACTIVE",
                    "ammo_pack": {"targets": [t0]},
                    "reasoning_matrix": [{
                        "reasoning_id": "FP-01",
                        "target_fn_id": t0,
                        "governing_physics_equation": "TODO_主导物理/力学方程",
                        "challenged_legacy_assumption": "TODO_质疑旧设计假设",
                        "theoretical_minimum_limit": "TODO_理论极限态",
                    }],
                    "ideas": [_mk_idea("IDEA-FP-01", "P3-1 第一性原理", "FP-01", "L3穿透单件级")],
                },
                "P3-2": {
                    "status": "ACTIVE",
                    "ammo_pack": {"targets": [t0]},
                    "reasoning_matrix": [{
                        "reasoning_id": "TRIZ-01",
                        "triz_tool": "TRIMMING",
                        "target_or_harmful_node": t0,
                        "trimmed_part_and_new_carrier_or_improving_worsening_params": f"TODO_裁剪对象 {p0_line}",
                        "inventive_principle_no_and_name": "#5 合并",
                    }],
                    "ideas": [_mk_idea("IDEA-TRIZ-01", "P3-2 TRIZ", "TRIZ-01", "L2跨组件架构级")],
                },
                "P3-3": {
                    "status": "ACTIVE",
                    "has_physical_teardown_report": False,
                    "ammo_pack": {"targets": [t0]},
                    "reasoning_matrix": [{
                        "reasoning_id": "BM-01",
                        "dimension": "TODO_对标维度",
                        "baseline_spec": "TODO_现基准",
                        "benchmark_a_spec": "TODO_标杆规格",
                        "benchmark_route_action": "ADAPT",
                        "teardown_verified": False,
                    }],
                    "ideas": [_mk_idea("IDEA-BM-01", "P3-3 竞品对标", "BM-01", "L3穿透单件级")],
                },
                "P3-4": {
                    "status": "ACTIVE",
                    "ammo_pack": {"targets": [t0]},
                    "reasoning_matrix": [{
                        "reasoning_id": "DFMA-01",
                        "scan_part_no": p0_line,
                        "q1_motion": "N",
                        "q2_diff_material": "N",
                        "q3_service": "N",
                        "q4_reg_boundary": "N",
                        "ecrs_action": "S",
                        "rationale": "TODO_DFMA四问分析结论",
                    }],
                    "ideas": [_mk_idea("IDEA-DFMA-01", "P3-4 DFMA与ECRS", "DFMA-01", "L2跨组件架构级")],
                },
                "P3-5": {
                    "status": "ACTIVE",
                    "ammo_pack": {"targets": [t0]},
                    "reasoning_matrix": [{
                        "reasoning_id": "BOP-01",
                        "current_spec": "TODO_现材料/表面",
                        "candidate_spec": "TODO_候选规格",
                        "dict_rate_delta": "TODO_字典单价差",
                        "boundary_limits": "TODO_耐温/耐蚀/绝缘极限",
                        "mandatory_dv_pv_gate": "TODO_强制DV/PV门禁",
                    }],
                    "ideas": [_mk_idea("IDEA-BOP-01", "P3-5 材工平台", "BOP-01", "L3穿透单件级")],
                },
            },
        }

    elif phase == "P4":
        p2d = _read_json(os.path.join(run_dir, "P2", "p2d_fast.json"))
        p36 = _read_json(os.path.join(run_dir, "P3", "p3_6_convergence_pool.json"))
        p2d_map = {r["fn_id"]: r for r in p2d.get("routing", [])}

        evals = []
        fmeas = []
        for idx, it in enumerate(p36.get("ideas", []), start=1):
            iid = it["idea_id"]
            pcode = f"PROP-{idx:02d}"
            evals.append({
                "idea_id": iid,
                "summary": it.get("description", ""),
                "scores": [3, 3, 3, 3, 3],
                "final_decision": f"YES ({pcode})",
                "proposal_group": f"{pcode} 主推提案包",
                "mutex_group": "",
                "offsetting_cost_risk": it.get("offsetting_cost_risk", "无显式增本风险"),
            })
            fns = it.get("target_fn_ids", [])
            f_str = "/".join(fns) if fns else "F01"
            why_chains = [p2d_map[f].get("fmea_s_chain", "") for f in fns if f in p2d_map]
            min_s = 9 if any("S=9" in w or "S=10" in w for w in why_chains) else 6
            fmeas.append({
                "fmea_id": f"FM-{idx:02d}",
                "fn_id": f_str,
                "carrier": ", ".join(it.get("target_part_nos", [])),
                "linked_idea_ids": [iid],
                "failure_mode": f"TODO_{iid}_潜在失效模式",
                "why_chain": " | ".join(w for w in why_chains if w) or f"S={min_s}",
                "failure_cause": "TODO_失效机理",
                "S": min_s,
                "O": 3,
                "D": 4,
                "current_controls": "TODO_现有控制",
                "vave_risk_req": "TODO_VAVE强制验证要求",
                "related_proposal": pcode,
                "yellow_signs": ["YS_NO_TEST_TRUTH"],
            })

        scaffold_obj = {
            "_meta": {"phase": "P4", "assembly_part_no": p1["assembly_part_no"]},
            "weights": [0.30, 0.25, 0.20, 0.15, 0.10],
            "fx_usd_cny": 6.7695,
            "baseline_summary": f"{p1['assembly_part_no']} 现状基线设计",
            "evaluations": evals,
            "fmea_rows": fmeas,
        }

    else:  # P5
        p4_short = _read_json(os.path.join(run_dir, "P4", "p4_merged_shortlist.json"))
        raw_host = p0.get("host_home_post")
        host_post = str(raw_host).strip().upper() if raw_host else "UNDECLARED"
        props_map: Dict[str, Dict[str, Any]] = {}
        for r in p4_short.get("shortlisted", []):
            pc = r.get("proposal_code", "PROP-01")
            if pc not in props_map:
                props_map[pc] = {
                    "mutex_group": r.get("mutex_group", ""),
                    "tooling_b_cny": 0.0,
                    "validation_c_cny": 0.0,
                    "notes": f"TODO_补充 {pc} 的 B 账模具与 C 账台架实价",
                }
        scaffold_obj = {
            "_meta": {"phase": "P5", "assembly_part_no": p1["assembly_part_no"], "host_home_post": host_post},
            "fx_usd_cny": 6.7695,
            "independent_reviewer": None,
            "independent_reviewer_dept": None,
            "approval_ref": None,
            "approval_timestamp": None,
            "mutex_primary_override": {},
            "proposals": props_map,
        }

    schema_errors = validate_phase_input_schema(phase, scaffold_obj)
    if schema_errors:
        raise ValueError(f"Scaffold self-check failed for {phase}: {schema_errors}")

    with open(out_p, "w", encoding="utf-8") as fp:
        json.dump(scaffold_obj, fp, ensure_ascii=False, indent=2)
    return os.path.abspath(out_p)


def check_unlock(run_dir: str, target_phase: str) -> bool:
    if target_phase not in PHASES:
        raise ValueError(f"Invalid phase: {target_phase}")
    if os.path.isfile(state_path(run_dir)):
        st = load_state(run_dir)
        if st.get("status") in ("CIRCUIT_BREAKER_TRIPPED", "LOOP_CIRCUIT_BREAKER", "BLOCKED"):
            print(f"LOCKED: pipeline_state status={st.get('status')}，严禁绕过熔断继续执行 {target_phase}", file=sys.stderr)
            return False
    idx = PHASES.index(target_phase)
    if idx == 0:
        return True
    try:
        from contamination_guard import verify_full_upstream_chain
        verify_full_upstream_chain(run_dir, target_phase)
        return True
    except Exception as exc:
        print(f"UNLOCK_DENIED({target_phase}): {exc}", file=sys.stderr)
        return False


def record_gate(run_dir: str, phase: str) -> Dict[str, Any]:
    state = load_state(run_dir)
    if state.get("status") in ("CIRCUIT_BREAKER_TRIPPED", "LOOP_CIRCUIT_BREAKER"):
        raise RuntimeError(
            f"CIRCUIT_BREAKER_LOCKED: pipeline_state 当前已处于熔断状态 {state.get('status')}，严禁通过 record-gate 强行推进！"
        )
    gate_file = os.path.join(run_dir, phase, "gate_report.json")
    if not os.path.exists(gate_file):
        raise FileNotFoundError(f"Missing gate_report.json for {phase}")
    with open(gate_file, "r", encoding="utf-8") as fp:
        gate = json.load(fp)
    gstatus = gate.get("status", "FAIL")
    if gstatus == "PASS":
        verify_upstream_gate_integrity(run_dir, phase)
    checked_at = str(gate.get("checked_at") or "")
    last_checked_map = state.setdefault("last_gate_checked_at", {})
    if checked_at and last_checked_map.get(phase) == checked_at and state["phase_status"].get(phase) == gstatus:
        return state
    if checked_at:
        last_checked_map[phase] = checked_at
    state["phase_status"][phase] = gstatus
    if gstatus != "PASS":
        if gstatus == "BLOCKED" or MAX_RETRIES[phase] == 0:
            state["status"] = "BLOCKED"
        else:
            state["retry_counts"][phase] += 1
            if state["retry_counts"][phase] > MAX_RETRIES[phase]:
                state["status"] = "CIRCUIT_BREAKER_TRIPPED"
            else:
                state["status"] = f"RETRY_{phase}"
    else:
        idx = PHASES.index(phase)
        if idx == len(PHASES) - 1:
            state["status"] = "COMPLETED"
            state["current_phase"] = "DONE"
        else:
            state["current_phase"] = PHASES[idx + 1]
            state["status"] = "RUNNING"
    state["history"].append({"ts": now_iso(), "phase": phase, "gate_status": gstatus})
    save_state(run_dir, state)
    return state


def main() -> int:
    parser = argparse.ArgumentParser(description="VAVE pipeline state manager")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_init = sub.add_parser("init")
    p_init.add_argument("--run-dir", required=False, default=None)
    p_init.add_argument("--final-dir", required=False, default="outputs/final")
    p_init.add_argument("--input", required=False, default=None)

    p_chk = sub.add_parser("check-unlock")
    p_chk.add_argument("--run-dir", required=True)
    p_chk.add_argument("--phase", required=True, choices=PHASES)

    p_rec = sub.add_parser("record-gate")
    p_rec.add_argument("--run-dir", required=True)
    p_rec.add_argument("--phase", required=True, choices=PHASES)

    p_loop = sub.add_parser("loopback")
    p_loop.add_argument("--run-dir", required=True)
    p_loop.add_argument("--loop", required=True, choices=sorted(LOOP_TARGETS.keys()))
    p_loop.add_argument("--reason", required=True)

    p_scaf = sub.add_parser("scaffold")
    p_scaf.add_argument("--run-dir", required=True)
    p_scaf.add_argument("--phase", required=True, choices=["P2", "P3", "P4", "P5"])
    p_scaf.add_argument("--output", default=None)

    p_val = sub.add_parser("validate-input")
    p_val.add_argument("--phase", required=True, choices=["P2", "P3", "P4", "P5"])
    p_val.add_argument("--input", required=True)
    p_val.add_argument("--run-dir", default=None)

    args = parser.parse_args()
    if args.cmd == "init":
        if args.input and str(args.input).strip():
            try:
                verify_run_path_isolation(args.run_dir or "", args.input, "input")
            except Exception as exc:
                print(f"BLOCKED: {exc}")
                return 2
        ok_pre, reason = preflight_check_input(args.input)
        if not ok_pre:
            print(format_usage_guide(reason))
            return 2
        if not args.run_dir or not str(args.run_dir).strip():
            print(format_usage_guide("已识别合法输入工作簿，但缺少运行目录参数 --run-dir（如 outputs/audit_trail/<run_id>）"))
            return 2
        st = init_run(args.run_dir, args.final_dir, args.input)
        print(json.dumps({"status": "OK", "run_id": st["run_id"]}, ensure_ascii=False))
        return 0
    if args.cmd == "check-unlock":
        try:
            ok = check_unlock(args.run_dir, args.phase)
            print(json.dumps({"phase": args.phase, "unlocked": ok}, ensure_ascii=False))
            return 0 if ok else 2
        except Exception as exc:
            print(f"BLOCKED: {exc}")
            return 2
    if args.cmd == "record-gate":
        try:
            st = record_gate(args.run_dir, args.phase)
            print(json.dumps({"phase": args.phase, "pipeline_status": st["status"]}, ensure_ascii=False))
            return 0 if st["phase_status"][args.phase] == "PASS" else 2
        except Exception as exc:
            print(f"BLOCKED: {exc}")
            return 2
    if args.cmd == "loopback":
        try:
            res = trigger_loopback(args.run_dir, args.loop, args.reason)
            print(json.dumps(res, ensure_ascii=False))
            return 0
        except Exception as exc:
            print(f"BLOCKED: {exc}")
            return 2
    if args.cmd == "scaffold":
        try:
            out_p = generate_scaffold(args.run_dir, args.phase, output_path=args.output)
            print(json.dumps({"status": "OK", "phase": args.phase, "scaffold_path": out_p}, ensure_ascii=False))
            return 0
        except Exception as exc:
            print(f"BLOCKED: {exc}")
            return 2
    if args.cmd == "validate-input":
        try:
            with open(args.input, "r", encoding="utf-8") as fp:
                payload = json.load(fp)
            errs = validate_phase_input_schema(args.phase, payload, run_dir=args.run_dir)
        except Exception as exc:
            errs = [f"无法读取或解析输入 JSON: {exc}"]
        print(json.dumps({"phase": args.phase, "status": "PASS" if not errs else "FAIL", "errors": errs}, ensure_ascii=False))
        return 0 if not errs else 2
    return 1


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
