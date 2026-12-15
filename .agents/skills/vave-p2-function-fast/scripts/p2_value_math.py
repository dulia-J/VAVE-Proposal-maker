# -*- coding: utf-8 -*-
"""
P2a~P2d 数学与逻辑计算引擎：
- P2a: 四问判定树自动归类 + ORG-01~04 门禁 + 100% 物理零件覆盖校验
- P2b: 5 专业 0-4 互补矩构建、传递环(序一致+三元环)检测、极差>=3 仲裁校验、FI_avg 计算
- P2c: RULE-1~RULE-4 客观成本分配（RULE-2 严格动态计算 MIN(0.95, finish_cost/est_index)）、双口径 VI、田中双曲线
- P2d: 动态 Cost-FAST Mermaid 图、路由表与 Why->FMEA S 传递表生成
"""

from __future__ import annotations

import argparse
import json
import os
import sys
from collections import Counter
from datetime import datetime, timezone
from typing import Any, Dict, List, Optional, Set, Tuple

QA_SCRIPT_DIR = os.path.abspath(
    os.path.join(os.path.dirname(__file__), "..", "..", "vave-qa-gatekeeper", "scripts")
)
if QA_SCRIPT_DIR not in sys.path:
    sys.path.insert(0, QA_SCRIPT_DIR)
from contamination_guard import verify_run_path_isolation, verify_upstream_gate_integrity


def _now_iso() -> str:
    return datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")


def _check_upstream_gate(run_dir: str, prev_phase: str) -> None:
    verify_upstream_gate_integrity(run_dir, prev_phase)


def classify_four_questions(test1: str, test2: str, test3: str, is_harmful: bool, is_high_level: bool) -> str:
    if is_high_level:
        return "高层目标(界外)"
    if is_harmful:
        return "有害副作用(直通TRIZ)"
    if test1 == "Y":
        return "基本功能(Basic)"
    if test2 == "N":
        return "不必要-纯多余无效"
    if test3 == "Y":
        return "设计衍生辅助功能"
    return "本质必要辅助功能"


def build_and_verify_matrix(upper_tri: List[List[int]], fn_ids: List[str]) -> Dict[str, Any]:
    n = len(fn_ids)
    mat = [[0] * n for _ in range(n)]
    for i in range(n):
        for j in range(i + 1, n):
            v = int(upper_tri[i][j])
            if v < 0 or v > 4:
                raise ValueError(f"评分越界: ({fn_ids[i]},{fn_ids[j]})={v}")
            mat[i][j] = v
            mat[j][i] = 4 - v

    # 1. Complementary error check
    comp_errors = 0
    for i in range(n):
        for j in range(i + 1, n):
            if mat[i][j] + mat[j][i] != 4:
                comp_errors += 1

    # 2. Row sums & order-consistency check
    sums = [sum(mat[i]) for i in range(n)]
    order_conflicts = 0
    for a in range(n):
        for b in range(n):
            if a != b and sums[a] > sums[b] and mat[a][b] < 2:
                order_conflicts += 1

    # 3. Directed 3-cycle check on strict wins (A>B>C>A) & mixed strong-weak cycles (A>B>C==A, Luce 1956 semiorder)
    tri_cycles = 0
    weak_tri_cycles = 0
    for a in range(n):
        for b in range(n):
            if a == b or mat[a][b] < 2:
                continue
            for c in range(n):
                if c in (a, b) or mat[b][c] < 2 or mat[c][a] < 2:
                    continue
                wins = (mat[a][b] > 2) + (mat[b][c] > 2) + (mat[c][a] > 2)
                if wins == 3:
                    tri_cycles += 1
                elif wins == 2:
                    weak_tri_cycles += 1

    tot_sum = sum(sums)
    fi = [round(s / tot_sum, 8) for s in sums]
    return {
        "matrix": mat,
        "row_sums": sums,
        "total_sum": tot_sum,
        "fi": fi,
        "comp_errors": comp_errors,
        "order_conflicts": order_conflicts,
        "tri_cycles": tri_cycles // 3,
        "weak_tri_cycles": weak_tri_cycles // 3,
    }


ALLOWED_DISCIPLINES = {"RD", "ME", "QE", "CE", "SALES"}


def _infer_discipline(ex: Dict[str, Any]) -> str:
    explicit = str(ex.get("domain") or ex.get("discipline") or "").strip().upper()
    if explicit:
        if explicit not in ALLOWED_DISCIPLINES:
            raise ValueError(
                f"UNKNOWN_EXPERT_DISCIPLINE: 专家 {ex.get('role')!r} 声明学科 '{explicit}' 非法，仅支持 {sorted(ALLOWED_DISCIPLINES)}"
            )
        return explicit
    role_u = str(ex.get("role", "") or "").upper()
    if any(tok in role_u for tok in ("R1", "RD", "研发", "DESIGN")):
        return "RD"
    if any(tok in role_u for tok in ("R2", "ME", "IE", "工艺", "制造", "PROCESS")):
        return "ME"
    if any(tok in role_u for tok in ("R3", "QE", "REG", "质量", "法规", "QUALITY")):
        return "QE"
    if any(tok in role_u for tok in ("R4", "CE", "成本", "COST")):
        return "CE"
    if any(tok in role_u for tok in ("R5", "SALES", "VOC", "市场", "售后", "MARKET")):
        return "SALES"
    raise ValueError(
        f"UNKNOWN_EXPERT_DISCIPLINE: 专家角色 {ex.get('role')!r} 无法识别标准专业领域 (RD/ME/QE/CE/SALES)，严禁静默算作独立学科"
    )


def _compute_pair_ranges(expert_mats: List[Dict[str, Any]], fn_ids: List[str]) -> Tuple[List[Dict[str, Any]], int]:
    n_fn = len(fn_ids)
    pair_ranges: List[Dict[str, Any]] = []
    max_range = 0
    for i in range(n_fn):
        for j in range(i + 1, n_fn):
            vals = [ex["matrix"][i][j] for ex in expert_mats]
            rng = max(vals) - min(vals)
            max_range = max(max_range, rng)
            pair_ranges.append({"pair": f"{fn_ids[i]}-{fn_ids[j]}", "values": vals, "range": rng})
    return pair_ranges, max_range


def _match_arbitration_log(fi: str, fj: str, logs: List[Dict[str, Any]]) -> bool:
    for lg in logs:
        p_txt = str(lg.get("pair", "") or "").upper()
        res_txt = str(lg.get("resolution", "") or "").strip()
        if not res_txt:
            continue
        if fi.upper() in p_txt and fj.upper() in p_txt:
            return True
    return False


def run_p2(run_dir: str, p2_input_path: str) -> Dict[str, Any]:
    verify_run_path_isolation(run_dir, p2_input_path, "p2_input")
    _check_upstream_gate(run_dir, "P1")
    with open(os.path.join(run_dir, "P0", "p0_inspection.json"), "r", encoding="utf-8") as fp:
        p0 = json.load(fp)
    with open(os.path.join(run_dir, "P1", "p1_cost_baseline.json"), "r", encoding="utf-8") as fp:
        p1 = json.load(fp)
    with open(p2_input_path, "r", encoding="utf-8") as fp:
        inp = json.load(fp)

    p1_lines = {x["part_no"]: x for x in p1["lines"]}
    p1_part_set = set(p1_lines.keys())
    p1_safety_parts: Set[str] = {x["part_no"] for x in p1["lines"] if x.get("safety_reg_flag") == "Y"}
    tg = p0.get("target_group", {})
    if tg.get("l1", {}).get("safety_reg_flag") == "Y":
        p1_safety_parts.add(tg["l1"]["part_no"])
    for sub in tg.get("non_leaf_subs", []):
        if sub.get("safety_reg_flag") == "Y":
            p1_safety_parts.add(sub["part_no"])
            p1_safety_parts.add(f"PROC-{sub['part_no']}")

    # ---------------- P2a: Functions & 4-Question Tree ----------------
    fns = inp["p2a"]["functions"]
    interfaces = inp["p2a"].get("interfaces", [])
    covered_parts = set()
    safety_conflict = 0
    safety_flag_downgrades: List[str] = []
    scoring_pool_ids: List[str] = []
    elim_pool_ids: List[str] = []
    harmful_ids: List[str] = []

    processed_fns: List[Dict[str, Any]] = []
    for f in fns:
        fid = f["fn_id"]
        is_hl = f.get("is_high_level", False)
        is_harm = f.get("is_harmful", False)
        cls = classify_four_questions(f["test1"], f["test2"], f["test3"], is_harm, is_hl)
        in_pool = (not is_hl) and (not is_harm) and ("不必要" not in cls)
        is_elim = "不必要" in cls
        carriers = list(f.get("carrier_part_nos", []))
        carried_safety = [cp for cp in carriers if cp in p1_safety_parts]

        if not is_harm and carried_safety and f.get("safety_reg_flag") != "Y":
            safety_conflict += 1
            safety_flag_downgrades.append(f"{fid}(承载P1安全件{carried_safety}却伪标safety_reg_flag={f.get('safety_reg_flag')!r})")
        if (f.get("safety_reg_flag") == "Y" or carried_safety) and is_elim:
            safety_conflict += 1
            safety_flag_downgrades.append(f"{fid}(安全件禁止标为不必要ELIM)")

        if in_pool:
            scoring_pool_ids.append(fid)
        if is_elim:
            elim_pool_ids.append(fid)
        if is_harm:
            harmful_ids.append(fid)
        for cp in carriers:
            covered_parts.add(cp)
        item = dict(f)
        item["computed_class"] = cls
        item["in_scoring_pool"] = in_pool
        item["is_elim"] = is_elim
        item["carried_safety_parts"] = carried_safety
        processed_fns.append(item)

    uncovered = sorted(p1_part_set - covered_parts)
    unstripped_redundant = [
        f["fn_id"] for f in processed_fns if f["test2"] == "N" and not f.get("is_harmful") and f["in_scoring_pool"]
    ]
    experts_raw = inp["p2b"].get("experts", [])
    n_experts_dim = len((experts_raw[0].get("final_upper_triangle") or experts_raw[0].get("upper_triangle", []))) if experts_raw else 0

    cross_l2_shared_functions: List[Dict[str, Any]] = []
    for f in processed_fns:
        if not f["in_scoring_pool"]:
            continue
        subs_hit = sorted({p1_lines[cp]["l2_sub_id"] for cp in f.get("carrier_part_nos", []) if cp in p1_lines})
        if len(subs_hit) >= 2:
            cross_l2_shared_functions.append({
                "fn_id": f["fn_id"],
                "l2_subs": subs_hit,
                "carriers": [cp for cp in f.get("carrier_part_nos", []) if cp in p1_lines],
            })

    if_ok = True
    if_detail = f"interfaces={len(interfaces)}, cross_l2_shared={len(cross_l2_shared_functions)}"
    if p1.get("max_depth", 1) >= 3:
        bad_if = [ifc for ifc in interfaces if not str(ifc.get("id", "")).startswith("IF-")]
        if not interfaces or bad_if:
            if_ok = False
            if_detail = f"3层以上BOM必须声明有效 IF-* 跨组件接口流 (当前={len(interfaces)}, 非法={bad_if})"

    org_gates = {
        "ORG-01": {
            "rule": "安全法规件禁标不必要且禁跨P1表降级",
            "value": safety_conflict,
            "safety_flag_downgrades": safety_flag_downgrades,
            "status": "PASS" if safety_conflict == 0 else "FAIL",
        },
        "ORG-02": {"rule": f"进5人0-4评分池数量>=3且匹配矩阵维度({n_experts_dim})", "value": len(scoring_pool_ids), "status": "PASS" if len(scoring_pool_ids) >= 3 and len(scoring_pool_ids) == n_experts_dim else "FAIL"},
        "ORG-03": {"rule": "全部Test2=N纯多余功能已剥离(禁凑假ELIM)", "value": len(elim_pool_ids), "status": "PASS" if not unstripped_redundant else "FAIL"},
        "ORG-04": {
            "rule": "有害副作用/工程冲突检查(>=0; 为0时提示复核)",
            "value": len(harmful_ids),
            "status": "PASS",
            "note": "已识别有害副作用直通TRIZ" if harmful_ids else "WARN: 未声明有害副作用，建议复核是否存在NVH/热/腐蚀/压降冲突",
        },
        "ORG-05": {"rule": "P1物理零件与工序100%覆盖", "value": len(uncovered), "status": "PASS" if not uncovered else "FAIL", "uncovered": uncovered},
        "ORG-06": {"rule": "多层级BOM跨组件接口流IF-*与重复载体核验", "value": len(interfaces), "detail": if_detail, "status": "PASS" if if_ok else "FAIL"},
    }

    p2a_out = {
        "generated_at": _now_iso(),
        "assembly_part_no": p1["assembly_part_no"],
        "analysis_level": p1["analysis_level"],
        "scoring_pool_ids": scoring_pool_ids,
        "elim_pool_ids": elim_pool_ids,
        "harmful_ids": harmful_ids,
        "functions": processed_fns,
        "interfaces": interfaces,
        "cross_l2_shared_functions": cross_l2_shared_functions,
        "org_gates": org_gates,
    }

    # ---------------- P2b: Cross-Domain 0-4 Scoring ----------------
    experts = inp["p2b"]["experts"]
    if len(experts) < 3:
        raise ValueError(f"跨专业评分专家席位不足 3 人 (实际 {len(experts)})")

    disciplines = [_infer_discipline(ex) for ex in experts]
    disc_counts = Counter(disciplines)
    over_quota = {d: c for d, c in disc_counts.items() if c > 2}
    if over_quota:
        raise ValueError(f"P2B_DISCIPLINE_QUOTA_VIOLATION: 同专业领域人数超过上限2人: {dict(disc_counts)}")
    if len(disc_counts) < 3:
        raise ValueError(f"P2B_DISCIPLINE_DIVERSITY_INSUFFICIENT: 不同专业领域不足3个: {dict(disc_counts)}")

    arbitration_logs = inp["p2b"].get("arbitration_logs", [])
    n_fn = len(scoring_pool_ids)
    expert_results: List[Dict[str, Any]] = []
    round1_results: List[Dict[str, Any]] = []
    has_all_round1 = all(ex.get("round1_upper_triangle") is not None for ex in experts)
    if not has_all_round1:
        raise ValueError(
            "P2B_ROUND1_MATRIX_MISSING: 所有专家均必须提供首轮独立矩阵 round1_upper_triangle，严禁缺失或仅填单轮最终矩阵"
        )

    for ex, disc in zip(experts, disciplines):
        final_tri = ex.get("final_upper_triangle") or ex.get("upper_triangle")
        if final_tri is None:
            raise ValueError(f"专家 {ex.get('role')} 缺少 upper_triangle / final_upper_triangle")
        res_m = build_and_verify_matrix(final_tri, scoring_pool_ids)
        ex_out = dict(ex)
        ex_out["discipline"] = disc
        ex_out["final_upper_triangle"] = final_tri
        ex_out["upper_triangle"] = final_tri
        ex_out.update(res_m)
        if has_all_round1:
            r1_m = build_and_verify_matrix(ex["round1_upper_triangle"], scoring_pool_ids)
            ex_out["round1_matrix_verified"] = r1_m
            round1_results.append(r1_m)
        expert_results.append(ex_out)

    pair_ranges, max_range = _compute_pair_ranges(expert_results, scoring_pool_ids)
    if max_range > 2:
        raise ValueError(f"P2B_FINAL_RANGE_UNCONVERGED: 终轮最大极差={max_range} > 2，未完成仲裁收敛")

    r1_pair_ranges: List[Dict[str, Any]] = []
    r1_max_range: Optional[int] = None
    if has_all_round1:
        r1_pair_ranges, r1_max_range = _compute_pair_ranges(round1_results, scoring_pool_ids)
        missing_arb: List[str] = []
        for i in range(n_fn):
            for j in range(i + 1, n_fn):
                vals_r1 = [rm["matrix"][i][j] for rm in round1_results]
                rng_r1 = max(vals_r1) - min(vals_r1)
                if rng_r1 >= 3 and not _match_arbitration_log(scoring_pool_ids[i], scoring_pool_ids[j], arbitration_logs):
                    missing_arb.append(f"{scoring_pool_ids[i]} vs {scoring_pool_ids[j]}(极差={rng_r1})")
        if missing_arb:
            raise ValueError(f"P2B_ARBITRATION_LOG_MISSING: 首轮极差>=3 配对缺少有效仲裁记录: {missing_arb}")

    has_effective_arb = any(int(lg.get("range", 0) or 0) >= 3 and str(lg.get("resolution", "") or "").strip() for lg in arbitration_logs)
    p2b_warnings: List[str] = []
    consensus_reasons: List[str] = []
    if not has_all_round1:
        consensus_reasons.append("缺少round1_upper_triangle首轮独立矩阵存盘")
    if r1_max_range is not None and r1_max_range <= 1:
        consensus_reasons.append(f"首轮全配对极差<=1(max={r1_max_range})无跨领域张力")
    elif not has_all_round1 and max_range <= 1 and not has_effective_arb:
        consensus_reasons.append(f"终轮全配对极差<=1(max={max_range})且无有效极差>=3仲裁记录")
    if consensus_reasons:
        p2b_warnings.append(f"WARN_CONSENSUS_NEED_HUMAN_REVIEW: {'; '.join(consensus_reasons)}")

    fi_avg = {
        scoring_pool_ids[i]: round(sum(ex["fi"][i] for ex in expert_results) / len(expert_results), 8)
        for i in range(n_fn)
    }

    p2b_yellow = sorted(set(p1.get("yellow_signs", []) + ["YS_AI_PRELIMINARY_SCORE"]))
    p2b_out = {
        "generated_at": _now_iso(),
        "scoring_pool_ids": scoring_pool_ids,
        "discipline_counts": dict(disc_counts),
        "experts": expert_results,
        "pair_ranges": pair_ranges,
        "max_final_range": max_range,
        "round1_pair_ranges": r1_pair_ranges,
        "max_round1_range": r1_max_range,
        "arbitration_logs": arbitration_logs,
        "consensus_audit": {
            "has_round1_matrices": has_all_round1,
            "need_human_review": bool(consensus_reasons),
            "reasons": consensus_reasons,
        },
        "warnings": p2b_warnings,
        "fi_avg": fi_avg,
        "fi_sum": round(sum(fi_avg.values()), 8),
        "yellow_signs": p2b_yellow,
        "evidence_source": "SOP:SOP-E4#2.1; SOP:ref-function-extraction-and-scoring-math#2",
    }

    # ---------------- P2c: RULE-1~4 Allocation & Dual VI ----------------
    allocs = inp["p2c"]["allocations"]
    all_target_fns = scoring_pool_ids + elim_pool_ids
    alloc_rows: List[Dict[str, Any]] = []
    fn_cost_total: Dict[str, float] = {fid: 0.0 for fid in all_target_fns}
    p2c_yellow = list(p2b_yellow)
    seen_alloc_parts: Set[str] = set()

    for row in allocs:
        pno = row["part_no"]
        if pno in seen_alloc_parts:
            raise ValueError(f"P2C_DUPLICATE_ALLOCATION: P2c 重复分配了零件 {pno}")
        seen_alloc_parts.add(pno)
        if pno not in p1_lines:
            raise ValueError(f"P2c 引用了不存在的 P1 件号: {pno}")
        p1_item = p1_lines[pno]
        ci_part = p1_item["ci_share"]
        rule = row["rule"]
        weights: Dict[str, float] = {fid: 0.0 for fid in all_target_fns}
        substrate_overlay_w: Optional[float] = None

        if rule == "RULE-2":
            fin_cost = p1_item["finish_cost"]
            est_idx = p1_item["est_index"]
            if est_idx <= 0 or fin_cost <= 0:
                raise ValueError(f"RULE-2 零件 {pno} 缺少有效 P1 表面处理费")
            surf_fn = row["surface_fn"]
            if surf_fn not in all_target_fns:
                raise ValueError(f"RULE-2 零件 {pno} surface_fn={surf_fn} 不在功能池中")
            surf_share = min(0.95, fin_cost / est_idx)
            rem_share = 1.0 - surf_share
            base_w = row["base_weights"]
            for k, v in base_w.items():
                if k not in all_target_fns:
                    raise ValueError(f"RULE-2 零件 {pno} base_weights 含未知功能 {k}")
                if float(v) < -1e-9:
                    raise ValueError(f"RULE-2 零件 {pno} base_weights 存在负权重 {k}={v}")
            if abs(sum(base_w.values()) - 1.0) > 1e-6:
                raise ValueError(f"RULE-2 零件 {pno} 基体分配之和 != 1.0")
            if float(base_w.get(surf_fn, 0.0)) >= 1.0 - 1e-9:
                raise ValueError(
                    f"RULE2_SELF_LOOP_ERROR: 零件 {pno} surface_fn({surf_fn}) 与 base_weights({base_w}) "
                    "构成自循环恒等式(weights≡1.0)，必须拆分独立表面功能或修正基体功能分配！"
                )
            substrate_overlay_w = float(base_w.get(surf_fn, 0.0))
            weights[surf_fn] = round(surf_share, 8)
            for k, v in base_w.items():
                weights[k] = round(weights.get(k, 0.0) + rem_share * v, 8)
            ev = f"CALC:MIN(0.95,{fin_cost:.4f}/{est_idx:.4f})={surf_share:.4f}; SOP:SOP-E4#3"
        else:
            raw_w = row["weights"]
            for k, v in raw_w.items():
                if k not in all_target_fns:
                    raise ValueError(f"P2c 零件 {pno} 引用了未知功能 {k}")
                if float(v) < -1e-9:
                    raise ValueError(f"P2c 零件 {pno} 存在负权重 {k}={v}")
                weights[k] = float(v)
            if rule == "RULE-3" and not row.get("has_cad_volume_proof", False):
                if "YS_ESTIMATED_RULE3_RATIO" not in p2c_yellow:
                    p2c_yellow.append("YS_ESTIMATED_RULE3_RATIO")
            ev = row.get("evidence_source") or "SOP:SOP-E4#3"

        if pno in p1_safety_parts:
            elim_w = {ef: weights[ef] for ef in elim_pool_ids if weights.get(ef, 0.0) > 1e-6}
            if elim_w:
                raise ValueError(f"ORG01_SAFETY_ELIM_ALLOC: 安全法规件 {pno} 不得向 ELIM 功能分配成本 {elim_w}")

        row_sum = sum(weights.values())
        if abs(row_sum - 1.0) > 1e-6:
            raise ValueError(f"P2c 零件 {pno} 功能权重之和={row_sum} != 1.0")

        for fid, w in weights.items():
            fn_cost_total[fid] += ci_part * w

        alloc_rows.append({
            "part_no": pno,
            "part_name": p1_item["part_name"],
            "l2_sub_id": p1_item["l2_sub_id"],
            "ci_part": ci_part,
            "rule": rule,
            "surface_fn": row.get("surface_fn") if rule == "RULE-2" else None,
            "base_weights": row.get("base_weights") if rule == "RULE-2" else None,
            "substrate_overlay_weight": substrate_overlay_w,
            "weights": weights,
            "row_sum": round(row_sum, 8),
            "basis": row["basis"],
            "evidence_source": ev,
        })

    missing_alloc_parts = sorted(p1_part_set - seen_alloc_parts)
    if missing_alloc_parts:
        raise ValueError(f"P2C_MISSING_ALLOCATION: P2c 漏分配 P1 零件/工序: {missing_alloc_parts}")

    # Function dual-pool summary + Tanaka hyperbola + SAVE Worth calibration
    nec_cost_sum = sum(fn_cost_total[fid] for fid in scoring_pool_ids)
    elim_cost_sum = sum(fn_cost_total[fid] for fid in elim_pool_ids)
    tanaka_2s = float(inp["p2c"].get("tanaka_2s", 0.02))
    worth_map = inp["p2c"].get("function_worth", {})
    extreme_vi_just_map = inp["p2c"].get("extreme_vi_justifications", {})

    fn_diag: List[Dict[str, Any]] = []
    fn_lookup = {f["fn_id"]: f for f in processed_fns}
    any_worth_missing = False
    for fid in scoring_pool_ids:
        ci_tot = fn_cost_total[fid]
        ci_nec = ci_tot / nec_cost_sum if nec_cost_sum else 0.0
        fi_val = fi_avg[fid]
        vi = fi_val / ci_nec if ci_nec else 0.0
        tanaka = ci_nec**2 - fi_val**2
        if tanaka > tanaka_2s:
            t_zone = "下界外(成本过剩!)"
        elif tanaka < -tanaka_2s:
            t_zone = "上界外(核心保护)"
        else:
            t_zone = "最合适区域内"
        if vi < 0.75:
            ch = "LV-A"
        elif vi < 1.00:
            ch = "LV-B"
        elif vi > 1.25:
            ch = "PROTECT"
        else:
            ch = "MONITOR"

        w_raw = worth_map.get(fid)
        if w_raw is None and fn_lookup[fid].get("worth_share") is not None:
            w_raw = {"worth_share": fn_lookup[fid]["worth_share"], "worth_basis": fn_lookup[fid].get("worth_basis", "")}
        worth_share: Optional[float] = None
        worth_basis: Optional[str] = None
        cost_gap: Optional[float] = None
        save_val_ratio: Optional[float] = None
        if w_raw is not None:
            if not isinstance(w_raw, dict):
                raise ValueError(f"P2C_WORTH_MISSING_BASIS: {fid} 的 worth_share 必须为含 worth_basis 的对象，禁止裸浮点跳过校准依据")
            w_val = float(w_raw["worth_share"])
            worth_basis = str(w_raw.get("worth_basis", "") or "").strip()
            if not worth_basis:
                raise ValueError(f"P2C_WORTH_MISSING_BASIS: {fid} 标定了 worth_share 但缺少 worth_basis")
            if w_val <= 0 or w_val > 1.0:
                raise ValueError(f"P2C_WORTH_OUT_OF_RANGE: {fid} worth_share={w_val} 须在 (0, 1.0] 内")
            worth_share = round(w_val, 8)
            cost_gap = round(ci_nec - worth_share, 8)
            save_val_ratio = round(worth_share / ci_nec, 6) if ci_nec > 0 else 0.0
        else:
            any_worth_missing = True

        vi_anomaly = vi > 5.0
        vi_just = str(extreme_vi_just_map.get(fid) or fn_lookup[fid].get("extreme_vi_justification") or "").strip() or None

        top_row = max(alloc_rows, key=lambda r: r["ci_part"] * r["weights"][fid])
        fn_diag.append({
            "fn_id": fid,
            "fn_name": fn_lookup[fid]["fn_name"],
            "ci_total": round(ci_tot, 8),
            "ci_nec": round(ci_nec, 8),
            "fi_avg": fi_val,
            "vi_func": round(vi, 6),
            "vi_anomaly": vi_anomaly,
            "extreme_vi_justification": vi_just,
            "worth_share": worth_share,
            "worth_basis": worth_basis,
            "cost_gap": cost_gap,
            "save_value_ratio": save_val_ratio,
            "tanaka_metric": round(tanaka, 6),
            "tanaka_zone": t_zone,
            "channel": ch,
            "top_driver_part": top_row["part_no"],
            "top_driver_name": top_row["part_name"],
            "evidence_source": f"CALC:VI=FI({fi_val:.4f})/CI_nec({ci_nec:.4f})",
        })

    if any_worth_missing and "YS_WORTH_UNSPECIFIED" not in p2c_yellow:
        p2c_yellow.append("YS_WORTH_UNSPECIFIED")

    for fid in elim_pool_ids:
        ci_tot = fn_cost_total[fid]
        top_row = max(alloc_rows, key=lambda r: r["ci_part"] * r["weights"][fid])
        fn_diag.append({
            "fn_id": fid,
            "fn_name": fn_lookup[fid]["fn_name"],
            "ci_total": round(ci_tot, 8),
            "ci_nec": 0.0,
            "fi_avg": 0.0,
            "vi_func": 0.0,
            "vi_anomaly": False,
            "extreme_vi_justification": None,
            "worth_share": 0.0,
            "worth_basis": "ELIM冗余功能最低必要成本=0",
            "cost_gap": round(ci_tot, 8),
            "save_value_ratio": 0.0,
            "tanaka_metric": 0.0,
            "tanaka_zone": "已先行剥离(不进0-4)",
            "channel": "ELIM",
            "top_driver_part": top_row["part_no"],
            "top_driver_name": top_row["part_name"],
            "evidence_source": "SOP:SOP-E2#2.1 (Test2=N 直通ELIM)",
        })

    # Compute FI_part and VI_part per component
    fn_ci_tot_map = {fid: fn_cost_total[fid] for fid in scoring_pool_ids}
    l2_diag_acc: Dict[str, Dict[str, float]] = {}
    for row in alloc_rows:
        fi_part = 0.0
        for fid in scoring_pool_ids:
            if fn_ci_tot_map[fid] > 0:
                fi_part += (row["ci_part"] * row["weights"][fid] / fn_ci_tot_map[fid]) * fi_avg[fid]
        row["fi_part"] = round(fi_part, 8)
        row["vi_part"] = round(fi_part / row["ci_part"], 6) if row["ci_part"] > 0 else 0.0
        sub_id = row["l2_sub_id"]
        if sub_id not in l2_diag_acc:
            l2_diag_acc[sub_id] = {"ci_sub": 0.0, "fi_sub": 0.0}
        l2_diag_acc[sub_id]["ci_sub"] += row["ci_part"]
        l2_diag_acc[sub_id]["fi_sub"] += fi_part

    l2_diagnosis: List[Dict[str, Any]] = []
    if p1.get("max_depth", 1) <= 2:
        diagnosis_granularity = "L2_COMPONENT_LEAF"
        for row in sorted(alloc_rows, key=lambda r: r["vi_part"]):
            vi_p = row["vi_part"]
            l2_diagnosis.append({
                "l2_sub_id": row["part_no"],
                "part_name": row["part_name"],
                "ci_sub": round(row["ci_part"], 8),
                "fi_sub": round(row["fi_part"], 8),
                "vi_sub": round(vi_p, 6),
                "diagnosis": "【低VI主攻零件!】优先识别架构整合与材料/工艺降本" if vi_p < 0.85 else ("【高价值保护】仅限良率/工艺效率微调" if vi_p > 1.25 else "【常规监控】"),
                "evidence_source": f"CALC:VI_part=FI_part/CI_part ({row['part_no']})",
            })
    else:
        diagnosis_granularity = "L2_SUBASSEMBLY"
        for sub_id, acc in l2_diag_acc.items():
            vi_sub = acc["fi_sub"] / acc["ci_sub"] if acc["ci_sub"] > 0 else 0.0
            l2_diagnosis.append({
                "l2_sub_id": sub_id,
                "ci_sub": round(acc["ci_sub"], 8),
                "fi_sub": round(acc["fi_sub"], 8),
                "vi_sub": round(vi_sub, 6),
                "diagnosis": "【低VI主攻L2子组件!】穿透§C锁定高成本L3零件与跨L2裁剪" if vi_sub < 0.85 else "【高价值保护/正常监控】",
                "evidence_source": f"CALC:VI_sub=FI_sub/CI_sub ({sub_id})",
            })

    vi_anomalies = [
        {"fn_id": d["fn_id"], "vi_func": d["vi_func"], "justified": bool(d["extreme_vi_justification"])}
        for d in fn_diag
        if d.get("vi_anomaly")
    ]
    p2c_warnings = list(p2b_warnings)
    if not any_worth_missing and scoring_pool_ids:
        nec_worth_sum = sum(
            float(d["worth_share"]) for d in fn_diag if d["fn_id"] in scoring_pool_ids and d.get("worth_share") is not None
        )
        if nec_worth_sum >= 0.999:
            p2c_warnings.append(
                f"WARN_SAVE_WORTH_SUM_NOT_LESS_THAN_1: 必要功能 Worth 之和={nec_worth_sum:.4f}>=1.0 违反 SAVE 最低必要成本理论"
            )
    if vi_anomalies:
        p2c_warnings.append(f"WARN_EXTREME_VI_MISMATCH: 检测到 VI>5.0 极端失配功能 {vi_anomalies}")

    p2c_out = {
        "generated_at": _now_iso(),
        "tanaka_2s": tanaka_2s,
        "diagnosis_granularity": diagnosis_granularity,
        "l2_diagnosis": l2_diagnosis,
        "function_diagnosis": fn_diag,
        "vi_anomalies": vi_anomalies,
        "warnings": p2c_warnings,
        "dual_pool_conservation": round(nec_cost_sum + elim_cost_sum, 8),
        "l2_ci_sum": round(sum(x["ci_sub"] for x in l2_diagnosis), 8),
        "l2_fi_sum": round(sum(x["fi_sub"] for x in l2_diagnosis), 8),
        "allocations": alloc_rows,
        "yellow_signs": p2c_yellow,
    }

    # ---------------- P2d: Cost-FAST & Routing + DAG Check ----------------
    diag_by_fn = {d["fn_id"]: d for d in fn_diag}
    routing_in = inp["p2d"]["routing"]
    routing_by_fn = {r["fn_id"]: r for r in routing_in}
    required_fast_nodes = set(scoring_pool_ids) | set(elim_pool_ids) | set(harmful_ids)
    missing_fast = sorted(required_fast_nodes - set(routing_by_fn.keys()))
    if missing_fast:
        raise ValueError(f"P2D_MISSING_ROUTING_NODES: P2d 缺少 FAST 路由节点: {missing_fast}")

    valid_roots = {"FH", "F-H", "F-L1"} | {f["fn_id"] for f in processed_fns if f.get("is_high_level")}
    for fid in scoring_pool_ids:
        cur = fid
        seen_dag: Set[str] = set()
        reached_root = False
        while cur:
            if cur in valid_roots:
                reached_root = True
                break
            if cur in seen_dag:
                raise ValueError(f"P2D_FAST_CYCLE: P2d why_parent 存在循环引用: {sorted(seen_dag)}")
            seen_dag.add(cur)
            r_node = routing_by_fn.get(cur)
            if not r_node:
                break
            wp = str(r_node.get("why_parent", "") or "").strip()
            if wp in ("", "—", "-"):
                break
            cur = wp
        if not reached_root:
            raise ValueError(f"P2D_FAST_DISCONNECTED: 必要功能 {fid} 未沿 why_parent 连通至顶层目标节点 {sorted(valid_roots)}")

    for fid in elim_pool_ids:
        wp = str(routing_by_fn[fid].get("why_parent", "") or "").strip()
        if wp not in ("", "—", "-"):
            raise ValueError(f"P2D_ELIM_NOT_ISOLATED: ELIM 冗余功能 {fid} 应为无父孤岛(why_parent='—'), 实得 {wp!r}")

    harmful_set = set(harmful_ids)
    channel_tokens = ("LV-A", "LV-B", "PROTECT", "MONITOR", "ELIM")
    routing_rows = []
    for r in routing_in:
        fid = r["fn_id"]
        d = diag_by_fn.get(fid)
        entry = dict(r)
        if d:
            decl_ch = str(r.get("channel") or "").strip().upper()
            if decl_ch and decl_ch != d["channel"]:
                raise ValueError(
                    f"P2D_CHANNEL_CONFLICT: {fid} 在 p2d 声明通道 {decl_ch} 与 P2c 机算通道 {d['channel']} 冲突"
                )
            nc = str(r.get("node_class", "") or "").strip()
            nc_upper = nc.upper()
            for tok in channel_tokens:
                if nc_upper.startswith(tok) and tok != d["channel"]:
                    raise ValueError(
                        f"P2D_CHANNEL_CONFLICT: {fid} node_class='{nc}' 指向通道 {tok}，与 P2c 机算 {d['channel']} 冲突"
                    )
            if "可消除" in nc and d["channel"] != "ELIM":
                raise ValueError(f"P2D_CHANNEL_CONFLICT: {fid} 非ELIM功能禁标 node_class='{nc}'")
            entry["ci_total"] = d["ci_total"]
            entry["fi_avg"] = d["fi_avg"]
            entry["vi_func"] = d["vi_func"]
            entry["channel"] = d["channel"]
            entry["top_driver_part"] = d["top_driver_part"]
            entry["worth_share"] = d.get("worth_share")
            entry["cost_gap"] = d.get("cost_gap")
        elif fid in harmful_set:
            entry["ci_total"] = None
            entry["fi_avg"] = None
            entry["vi_func"] = None
            entry["channel"] = "H*"
            entry["top_driver_part"] = r.get("carrier", "-")
            entry["worth_share"] = None
            entry["cost_gap"] = None
        else:
            raise ValueError(f"P2D_UNKNOWN_FN_ID: P2d 路由节点 {fid!r} 未在 P2a 功能或有害节点中定义")
        routing_rows.append(entry)

    p2d_out = {
        "generated_at": _now_iso(),
        "assembly_part_no": p1["assembly_part_no"],
        "routing": routing_rows,
        "interfaces": interfaces,
        "warnings": p2c_warnings,
        "yellow_signs": p2c_yellow,
        "evidence_source": "SOP:SOP-E2#2.2; SOP:ref-tanaka-vi-and-fast-routing#3",
    }

    return {"p2a": p2a_out, "p2b": p2b_out, "p2c": p2c_out, "p2d": p2d_out}


def write_p2d_md(out_path: str, p2a: Dict[str, Any], p2c: Dict[str, Any], p2d: Dict[str, Any]) -> None:
    hl_name = next(
        (f["fn_name"] for f in p2a.get("functions", []) if f.get("is_high_level")),
        f"保障 {p2d['assembly_part_no']} 核心系统功能与合规边界",
    )
    fn_by_id = {f["fn_id"]: f for f in p2a.get("functions", [])}
    lines = [
        f"# P2d 精简精准 Cost-FAST 导航图与路由表 — `{p2d['assembly_part_no']}`",
        "",
        f"- **激活黄签**：`{', '.join(p2d['yellow_signs'])}`",
        f"- **诊断粒度**：`{p2c.get('diagnosis_granularity', 'L2_SUBASSEMBLY')}`",
    ]
    if p2c.get("vi_anomalies"):
        lines.append(f"- **⚠️ VI>5.0 极端失配告警**：`{p2c['vi_anomalies']}`")
    lines.extend([
        "",
        "## 主分析层级子组件/零件诊断表",
        "| 子组件/零件 | CI_sub | FI_sub | VI_sub | 主分析诊断指令 |",
        "|---|---|---|---|---|",
    ])
    for s in p2c["l2_diagnosis"]:
        lbl_id = f"{s['l2_sub_id']} ({s['part_name']})" if s.get("part_name") else s["l2_sub_id"]
        lines.append(f"| `{lbl_id}` | {s['ci_sub']*100:.2f}% | {s['fi_sub']*100:.2f}% | {s['vi_sub']:.3f} | {s['diagnosis']} |")

    lines.extend([
        "",
        "## 精简 Cost-FAST 结构图 (Mermaid)",
        "```mermaid",
        "flowchart LR",
        "    classDef protect fill:#e6f4ea,stroke:#1e8e3e,color:#0d652d;",
        "    classDef target fill:#fef7e0,stroke:#f9ab00,color:#b06000;",
        "    classDef elim fill:#f1f3f4,stroke:#5f6368,stroke-dasharray: 5 5;",
        "    classDef harmful fill:#fce8e6,stroke:#d93025,color:#a50e0e;",
        f"    FH[\"F-H: {hl_name}\"]",
    ])
    for r in p2d["routing"]:
        fid = r["fn_id"]
        fn_meta = fn_by_id.get(fid, {})
        ch = r.get("channel", "")
        lbl = f"{fid}: {r['fn_name']}\\nVI={r['vi_func']:.3f} | {ch}" if r["vi_func"] is not None else f"{fid}: {r['fn_name']}\\n{ch}"
        cls_suffix = ""
        if fn_meta.get("is_harmful") or ch == "TRIZ靶点":
            cls_suffix = ":::harmful"
        elif ch == "ELIM":
            cls_suffix = ":::elim"
        elif ch == "PROTECT":
            cls_suffix = ":::protect"
        elif ch in ("LV-A", "LV-B"):
            cls_suffix = ":::target"
        lines.append(f"    {fid}[\"{lbl}\"]{cls_suffix}")
        parent = r.get("why_parent", "FH")
        if parent and parent != "—":
            if fn_meta.get("is_harmful"):
                lines.append(f"    {parent} -. Harmful .-> {fid}")
            elif fn_meta.get("test3") == "Y" and not fn_meta.get("is_elim"):
                lines.append(f"    {parent} -. When .-> {fid}")
            else:
                lines.append(f"    {parent} --> {fid}")
    lines.extend([
        "```",
        "",
        "## FAST 节点剪断路由与 FMEA 严重度传递表",
        "| 节点 | 功能名称 | 节点类别 | CI | FI | VI | Worth | CostGap | 作战通道 | 剪断路由 → P3 | FAST Why → FMEA 严重度 S |",
        "|---|---|---|---|---|---|---|---|---|---|---|",
    ])
    for r in p2d["routing"]:
        ci_s = f"{r['ci_total']*100:.2f}%" if r["ci_total"] is not None else "—"
        fi_s = f"{r['fi_avg']*100:.2f}%" if r["fi_avg"] is not None else "—"
        vi_s = f"{r['vi_func']:.3f}" if r["vi_func"] is not None else "—"
        w_s = f"{r['worth_share']*100:.2f}%" if r.get("worth_share") is not None else "—"
        g_s = f"{r['cost_gap']*100:.2f}%" if r.get("cost_gap") is not None else "—"
        lines.append(
            f"| `{r['fn_id']}` | {r['fn_name']} | {r['node_class']} | {ci_s} | {fi_s} | {vi_s} | {w_s} | {g_s} | "
            f"`{r['channel']}` | {r['p3_route']} | {r['fmea_s_chain']} |"
        )
    with open(out_path, "w", encoding="utf-8") as fp:
        fp.write("\n".join(lines) + "\n")


def main() -> int:
    parser = argparse.ArgumentParser(description="VAVE P2a-P2d math and FAST engine")
    parser.add_argument("--run-dir", required=True)
    parser.add_argument("--p2-input", required=True)
    args = parser.parse_args()

    p2_dir = os.path.join(args.run_dir, "P2")
    os.makedirs(p2_dir, exist_ok=True)
    try:
        res = run_p2(args.run_dir, args.p2_input)
    except Exception as exc:
        print(f"BLOCKED/ERROR: {exc}")
        return 2

    with open(os.path.join(p2_dir, "p2a_functions.json"), "w", encoding="utf-8") as fp:
        json.dump(res["p2a"], fp, ensure_ascii=False, indent=2)
    with open(os.path.join(p2_dir, "p2b_scoring.json"), "w", encoding="utf-8") as fp:
        json.dump(res["p2b"], fp, ensure_ascii=False, indent=2)
    with open(os.path.join(p2_dir, "p2c_value_matrix.json"), "w", encoding="utf-8") as fp:
        json.dump(res["p2c"], fp, ensure_ascii=False, indent=2)
    with open(os.path.join(p2_dir, "p2d_fast.json"), "w", encoding="utf-8") as fp:
        json.dump(res["p2d"], fp, ensure_ascii=False, indent=2)
    write_p2d_md(os.path.join(p2_dir, "p2d_fast.md"), res["p2a"], res["p2c"], res["p2d"])
    failed_org = [k for k, v in res["p2a"]["org_gates"].items() if v.get("status") != "PASS"]
    if failed_org:
        print(
            f"BLOCKED/FAIL: P2 ORG gate FAIL ({','.join(failed_org)}) "
            f"FI_sum={res['p2b']['fi_sum']:.6f}, dual_pool={res['p2c']['dual_pool_conservation']:.6f}."
        )
        return 2
    print(f"PASS: P2 computed FI_sum={res['p2b']['fi_sum']:.6f}, dual_pool={res['p2c']['dual_pool_conservation']:.6f}.")
    return 0


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
