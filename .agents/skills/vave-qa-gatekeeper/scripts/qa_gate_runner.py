# -*- coding: utf-8 -*-
"""
独立第三层质检与防幻觉门禁校验器 (`vave-qa-gatekeeper`)。
仅从磁盘读取 audit_trail 与 final 产物，执行确定性数学、规则、红线、黄签、溯源及物理隔离校验，
签发各阶段 gate_report.json。任一阻塞断言失败则返回退出码 2。
"""

from __future__ import annotations

import argparse
from collections import Counter
import json
import os
import re
import sys
from datetime import datetime, timezone
from typing import Any, Dict, List, Optional, Set

import openpyxl

from contamination_guard import (
    collect_final_deliverable_hashes,
    collect_phase_artifact_hashes,
    collect_phase_input_hashes,
    compute_file_sha256,
    scan_contamination,
    verify_upstream_gate_integrity,
)
from qa_independent_specs import (
    EVIDENCE_RE,
    FINAL_FILE_RE,
    FINAL_SHEET_NAME,
    LEDGER_SHEET_NAME,
    P3_REASONING_REQUIRED_KEYS,
    QA_COST_DICT,
    QA_FROZEN_WEIGHTS,
    SUMMARY_EXPECTED_HEADERS,
    SUMMARY_FORBIDDEN_HEADERS,
    SUMMARY_SHEET_NAME,
    TRACE_SHEET_NAME,
    TRACK_A_MODES,
    qa_build_bom_hierarchy_resolver,
    qa_compute_cum_qty_map,
    qa_compute_multiplicative_savings,
    qa_evaluate_stage1_redline,
    qa_extract_why_min_s,
    qa_format_component_paths_cell,
    qa_normalize_mutex_cluster_key,
    qa_official_aiag_vda_ap,
    qa_recompute_p1_from_snapshot,
    qa_safety_policy_gate,
    qa_subtree_lines,
    qa_validate_scoring_anchors,
    qa_verify_baseline_lock,
    qa_verify_calc,
)

REPO_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", "..", ".."))

BAD_EXCEL_TOKENS = ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!")
BANNED_EXCEL_FUNCS = ("XLOOKUP(", "TEXTJOIN(", "XMATCH(", "FILTER(", "UNIQUE(")
QA_ALLOWED_PROTECT_ACTIONS = {"yield_nesting", "process_efficiency", "non_load_topology"}
QA_PROTECT_DEGRADE_RE = re.compile(
    r"(降规|减容|减电容量|削弱强度|取消防腐|取消密封|取消电泳|去掉防腐|去掉密封|降低绝缘|降载流|无补偿减薄|削弱防护)"
)


def _now_iso() -> str:
    return datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")


def _load_json(path: str) -> Dict[str, Any]:
    with open(path, "r", encoding="utf-8") as fp:
        return json.load(fp)


def _add_assert(
    assertions: List[Dict[str, Any]],
    aid: str,
    rule: str,
    expected: str,
    actual: str,
    ok: bool,
    fail_status: str = "FAIL",
) -> None:
    assertions.append({
        "id": aid,
        "rule": rule,
        "expected": expected,
        "actual": actual,
        "status": "PASS" if ok else fail_status,
    })


def check_p0(run_dir: str) -> Dict[str, Any]:
    p0_dir = os.path.join(run_dir, "P0")
    insp_path = os.path.join(p0_dir, "p0_inspection.json")
    assertions: List[Dict[str, Any]] = []
    if not os.path.exists(insp_path):
        _add_assert(assertions, "QA-P0-00", "P0体检文件存在", "exists", "missing", False, "BLOCKED")
        return {"phase": "P0", "status": "BLOCKED", "assertions": assertions, "blocking_errors": ["缺少 p0_inspection.json"], "warnings": [], "yellow_signs": []}

    p0 = _load_json(insp_path)
    is_pass = p0.get("status") == "PASS" and p0.get("missing_count", 1) == 0
    _add_assert(
        assertions,
        "QA-P0-01",
        "三级必填/上下文/拓扑/字典零兜底全检",
        "status=PASS & missing_count=0",
        f"status={p0.get('status')}, missing={p0.get('missing_count')}",
        is_pass,
        "BLOCKED",
    )
    if not is_pass:
        chk_exists = os.path.exists(os.path.join(p0_dir, "missing_data_checklist.md"))
        _add_assert(assertions, "QA-P0-02", "阻断时必须产出缺失数据明细清单", "exists", str(chk_exists), chk_exists, "BLOCKED")
        return {
            "phase": "P0",
            "status": "BLOCKED",
            "assertions": assertions,
            "blocking_errors": [f"P0 输入缺失阻断 ({p0.get('missing_count')}项)"],
            "warnings": [],
            "yellow_signs": [],
        }

    _add_assert(
        assertions,
        "QA-P0-03",
        "目标总成与分析层级已锁定",
        "non-empty target_assembly & analysis_level",
        f"{p0.get('target_assembly')} / {p0.get('analysis_level')}",
        bool(p0.get("target_assembly") and p0.get("analysis_level")),
    )
    if p0.get("cost_mode") == "COST_L3":
        _add_assert(
            assertions,
            "QA-P0-04",
            "COST_L3 必须挂 YS_NO_ACTUAL_COST_CI_ONLY",
            "present",
            str(p0.get("yellow_signs")),
            "YS_NO_ACTUAL_COST_CI_ONLY" in p0.get("yellow_signs", []),
        )
    elif p0.get("cost_mode") == "COST_L1_MIXED":
        _add_assert(
            assertions,
            "QA-P0-05",
            "COST_L1_MIXED 必须挂 YS_MIXED_QUOTE_PARTIAL_EST",
            "present",
            str(p0.get("yellow_signs")),
            "YS_MIXED_QUOTE_PARTIAL_EST" in p0.get("yellow_signs", []),
        )

    # QA-P0-06: Independent snapshot recalculation (input_sha256, L1 target, 7 context params, cost_mode)
    snap_path = os.path.join(p0_dir, "input_snapshot.json")
    p0_06_errs: List[str] = []
    if not os.path.isfile(snap_path):
        p0_06_errs.append("missing_input_snapshot.json")
    else:
        snap = _load_json(snap_path)
        if not snap.get("input_sha256") or snap.get("input_sha256") != p0.get("input_sha256"):
            p0_06_errs.append("input_sha256_mismatch")
        raw_inp_p = str(snap.get("input_path") or p0.get("input_path") or "").strip()
        if raw_inp_p and os.path.isfile(raw_inp_p):
            live_sha = compute_file_sha256(raw_inp_p)
            if live_sha != snap.get("input_sha256"):
                p0_06_errs.append(f"raw_xlsx_sha256_tampered({live_sha[:12]}!={str(snap.get('input_sha256'))[:12]})")
        if p0.get("host_home_post") in (None, "", "UNDECLARED") and "YS_UNDECLARED_HOST_POST" not in p0.get("yellow_signs", []):
            p0_06_errs.append("undeclared_host_post_missing_yellow_sign")
        l1_parts = {
            str(r.get("part_no", "")).strip()
            for r in snap.get("bom_rows", [])
            if int(r.get("bom_level") or 0) == 1 and str(r.get("part_no", "")).strip()
        }
        tgt_assy = str(p0.get("target_assembly") or "").strip()
        if not tgt_assy or tgt_assy not in l1_parts:
            p0_06_errs.append(f"target_assembly_not_l1({tgt_assy})")
        ctx = p0.get("context", {})
        snap_rows = (snap.get("context_raw") or {}).get("rows") or {}
        ctx_snap_num_pairs = (
            ("annual_volume_q", "预估年产量 Q"),
            ("remaining_life_l", "剩余生命周期 L"),
            ("target_saving_rate", "目标单件降本率"),
            ("max_payback_months", "允许最长静态回收期"),
        )
        for ck, s_label in ctx_snap_num_pairs:
            if s_label in snap_rows and snap_rows[s_label].get("value") is not None:
                try:
                    sv = float(snap_rows[s_label]["value"])
                    cv = float(ctx.get(ck) or 0.0)
                    if abs(sv - cv) > 1e-6:
                        p0_06_errs.append(f"snapshot_ctx_mismatch_{ck}({sv}!={cv})")
                except (TypeError, ValueError):
                    p0_06_errs.append(f"snapshot_ctx_non_numeric_{ck}")
        for sk in ("target_object", "target_scope_level", "mandatory_redlines"):
            if not str(ctx.get(sk, "") or "").strip():
                p0_06_errs.append(f"missing_ctx_{sk}")
        for nk in ("annual_volume_q", "remaining_life_l", "target_saving_rate", "max_payback_months"):
            if float(ctx.get(nk) or 0.0) <= 0.0:
                p0_06_errs.append(f"invalid_ctx_{nk}")

        leaves = p0.get("target_group", {}).get("leaf_parts", [])
        if not leaves:
            p0_06_errs.append("empty_leaf_parts")
        else:
            priced_cnt = sum(
                1
                for lp in leaves
                if lp.get("unit_cost_cny") is not None
                and float(lp.get("unit_cost_cny") or 0.0) > 0
                and bool(str(lp.get("cost_source", "") or "").strip())
            )
            l1_unit = p0.get("target_group", {}).get("l1", {}).get("unit_cost_cny")
            anchor_val = ctx.get("total_cost_anchor") or l1_unit
            if priced_cnt == len(leaves):
                exp_mode = "COST_L1"
            elif priced_cnt > 0:
                exp_mode = "COST_L1_MIXED"
            elif anchor_val is not None:
                exp_mode = "COST_L2"
            else:
                exp_mode = "COST_L3"
            if exp_mode != p0.get("cost_mode"):
                p0_06_errs.append(f"cost_mode({p0.get('cost_mode')}!={exp_mode})")
    _add_assert(
        assertions,
        "QA-P0-06",
        "P0 快照独立重算：7项上下文必填、L1目标总成、input_sha256 与 cost_mode 一致",
        "0 errors",
        str(p0_06_errs),
        not p0_06_errs,
    )

    ok = all(a["status"] == "PASS" for a in assertions)
    return {
        "phase": "P0",
        "status": "PASS" if ok else "FAIL",
        "assertions": assertions,
        "blocking_errors": [a["rule"] for a in assertions if a["status"] != "PASS"],
        "warnings": [c["detail"] for c in p0.get("checks", []) if c.get("status") == "WARN"],
        "yellow_signs": p0.get("yellow_signs", []),
    }


def _upstream_assert(assertions: List[Dict[str, Any]], aid: str, run_dir: str, prev_phase: str) -> bool:
    try:
        verify_upstream_gate_integrity(run_dir, prev_phase)
        _add_assert(assertions, aid, f"{prev_phase} 上游门禁PASS且工件哈希血缘未被篡改", "PASS & valid hashes", "PASS", True)
        return True
    except Exception as exc:
        _add_assert(assertions, aid, f"{prev_phase} 上游门禁PASS且工件哈希血缘未被篡改", "PASS & valid hashes", str(exc), False)
        return False


def check_p1(run_dir: str) -> Dict[str, Any]:
    p1 = _load_json(os.path.join(run_dir, "P1", "p1_cost_baseline.json"))
    assertions: List[Dict[str, Any]] = []
    _upstream_assert(assertions, "QA-P1-00", run_dir, "P0")
    lines = p1["lines"]
    ci_sum = sum(x["ci_share"] for x in lines)
    _add_assert(assertions, "QA-P1-01", "底层明细成本占比守恒 ΣCI=100%", "1.0±1e-6", f"{ci_sum:.8f}", abs(ci_sum - 1.0) < 1e-6)
    sub_sum = sum(p1["l2_summary"].values())
    _add_assert(assertions, "QA-P1-02", "L2子组件汇总占比守恒 ΣCI_sub=100%", "1.0±1e-6", f"{sub_sum:.8f}", abs(sub_sum - 1.0) < 1e-6)

    l2_mat_leak = [x["part_no"] for x in lines if str(x.get("category", "")).endswith("组装工序") and x["mat_cost"] != 0]
    _add_assert(assertions, "QA-P1-03", "多层BOM防重：组装工序行材料费=0", "0 leaks", str(l2_mat_leak), not l2_mat_leak)

    if p1["cost_mode"] == "COST_L3":
        fabricated = [x["part_no"] for x in lines if x.get("effective_cost_cny") is not None]
        _add_assert(assertions, "QA-P1-04", "COST_L3 严禁编造人民币合同单价", "0 fabricated", str(fabricated), not fabricated)
        _add_assert(
            assertions,
            "QA-P1-05",
            "COST_L3 必须挂 YS_NO_ACTUAL_COST_CI_ONLY",
            "present",
            str(p1.get("yellow_signs")),
            "YS_NO_ACTUAL_COST_CI_ONLY" in p1.get("yellow_signs", []),
        )
    elif p1["cost_mode"] == "COST_L1_MIXED":
        _add_assert(
            assertions,
            "QA-P1-05",
            "COST_L1_MIXED 必须挂 YS_MIXED_QUOTE_PARTIAL_EST",
            "present",
            str(p1.get("yellow_signs")),
            "YS_MIXED_QUOTE_PARTIAL_EST" in p1.get("yellow_signs", []),
        )

    bad_ev = [x["part_no"] for x in lines if not EVIDENCE_RE.match(str(x.get("evidence_source", "")))]
    _add_assert(assertions, "QA-P1-06", "逐行合法 evidence_source 溯源", "0 invalid", str(bad_ev), not bad_ev)

    snapshot = _load_json(os.path.join(run_dir, "P0", "input_snapshot.json"))
    exp_cum_map = qa_compute_cum_qty_map(snapshot, p1["assembly_part_no"])
    cum_mismatches = []
    for x in lines:
        pno = x["part_no"]
        raw_sub = (
            pno[5:]
            if pno.startswith("PROC-") and not pno.endswith(("-EOL", "-ASSY", "-ED", "-POWDER", "-PAINT", "-PHOS", "-ANODIZE", "-ASSY-VARIANCE"))
            else pno
        )
        if raw_sub in exp_cum_map:
            exp_q = exp_cum_map[raw_sub]
            act_q = float(x.get("cumulative_qty") or x.get("qty") or 0.0)
            if abs(act_q - exp_q) > 1e-4 or abs(float(x.get("qty") or 0.0) - exp_q) > 1e-4:
                cum_mismatches.append(f"{pno}({act_q}!={exp_q})")
    _add_assert(assertions, "QA-P1-08", "多层级BOM父链用量累乘(cumulative_qty)与数量核验", "0 mismatches", str(cum_mismatches), not cum_mismatches)

    # QA-P1-09: Independent verification of 4-segment arithmetic & ci_share ratio
    seg_errs: List[str] = []
    est_sum_calc = 0.0
    reported_sum = float(p1.get("est_index_sum") or 0.0)
    for x in lines:
        seg_tot = (
            float(x.get("mat_cost") or 0.0)
            + float(x.get("proc_cost") or 0.0)
            + float(x.get("finish_cost") or 0.0)
            + float(x.get("bop_or_assy") or 0.0)
        )
        row_est = float(x.get("est_index") or 0.0)
        est_sum_calc += row_est
        if abs(seg_tot - row_est) > max(0.01 * abs(row_est), 1e-2):
            seg_errs.append(f"{x['part_no']}(seg={seg_tot:.4f}!=est={row_est:.4f})")
        if reported_sum > 1e-12:
            exp_ci = row_est / reported_sum
            if abs(float(x.get("ci_share") or 0.0) - exp_ci) > 1e-5:
                seg_errs.append(f"{x['part_no']}(ci={x.get('ci_share')}!=calc={exp_ci:.6f})")
    if abs(est_sum_calc - reported_sum) > max(1e-2, 0.001 * max(reported_sum, 1.0)):
        seg_errs.append(f"est_index_sum({reported_sum:.4f}!={est_sum_calc:.4f})")
    _add_assert(assertions, "QA-P1-09", "P1 逐行四段式合计=est_index 及 ci_share=est_index/sum 独立复算", "0 errors", str(seg_errs), not seg_errs)

    if p1["cost_mode"] != "COST_L1":
        p0 = _load_json(os.path.join(run_dir, "P0", "p0_inspection.json"))
        leaves = p0.get("target_group", {}).get("leaf_parts", [])
        has_unspec_holes = any(
            lp["make_or_buy"] == "自制件"
            and lp["process_family"] in ("stamping", "stamping_overmold")
            and lp["hole_count"] is None
            and not (lp.get("unit_cost_cny") is not None and float(lp["unit_cost_cny"]) > 0 and bool(str(lp.get("cost_source", "") or "").strip()))
            for lp in leaves
        )
        if has_unspec_holes:
            _add_assert(
                assertions,
                "QA-P1-07",
                "冲压孔数未公开按0保守计算必挂 YS_HOLE_COUNT_UNSPECIFIED",
                "present",
                str(p1.get("yellow_signs")),
                "YS_HOLE_COUNT_UNSPECIFIED" in p1.get("yellow_signs", []),
            )

    p1_recomp_errs = qa_recompute_p1_from_snapshot(snapshot, _load_json(os.path.join(run_dir, "P0", "p0_inspection.json")), p1)
    _add_assert(
        assertions,
        "QA-P1-10",
        "P1 从原始 P0 快照与 43 行成本字典独立重算四段式费用与直接报价核验",
        "0 recompute errors",
        str(p1_recomp_errs),
        not p1_recomp_errs,
    )

    ok = all(a["status"] == "PASS" for a in assertions)
    return {
        "phase": "P1",
        "status": "PASS" if ok else "FAIL",
        "assertions": assertions,
        "blocking_errors": [a["rule"] for a in assertions if a["status"] != "PASS"],
        "warnings": list(p1.get("warnings", []) or []),
        "yellow_signs": p1.get("yellow_signs", []),
    }


def check_p2(run_dir: str) -> Dict[str, Any]:
    p0 = _load_json(os.path.join(run_dir, "P0", "p0_inspection.json"))
    snapshot = _load_json(os.path.join(run_dir, "P0", "input_snapshot.json"))
    p1 = _load_json(os.path.join(run_dir, "P1", "p1_cost_baseline.json"))
    p2a = _load_json(os.path.join(run_dir, "P2", "p2a_functions.json"))
    p2b = _load_json(os.path.join(run_dir, "P2", "p2b_scoring.json"))
    p2c = _load_json(os.path.join(run_dir, "P2", "p2c_value_matrix.json"))
    p2d = _load_json(os.path.join(run_dir, "P2", "p2d_fast.json"))

    assertions: List[Dict[str, Any]] = []
    _upstream_assert(assertions, "QA-P2-00", run_dir, "P1")
    org_fails = [k for k, v in p2a["org_gates"].items() if v["status"] != "PASS"]
    _add_assert(assertions, "QA-P2-01", "P2a 四问整理与覆盖门禁全 PASS", "0 fails", str(org_fails), not org_fails)

    bad_comp = [e["role"] for e in p2b["experts"] if e["comp_errors"] != 0]
    bad_cyc = [
        e["role"]
        for e in p2b["experts"]
        if e["order_conflicts"] != 0 or e["tri_cycles"] != 0 or e.get("weak_tri_cycles", 0) != 0
    ]
    exp_cnt_ok = len(p2b["experts"]) >= 3
    _add_assert(
        assertions,
        "QA-P2-02",
        "P2b 跨专业(>=3席)矩阵互补误差=0且强弱传递环=0",
        "0 comp, 0 cycles, >=3 experts",
        f"experts={len(p2b['experts'])}, comp={bad_comp}, cyc={bad_cyc}",
        exp_cnt_ok and not bad_comp and not bad_cyc,
    )
    _add_assert(assertions, "QA-P2-03", "P2b 终轮极差<=2且ΣFI=100%", "max<=2, sum=1.0", f"max={p2b['max_final_range']}, sum={p2b['fi_sum']}", p2b["max_final_range"] <= 2 and abs(p2b["fi_sum"] - 1.0) < 1e-6)
    _add_assert(assertions, "QA-P2-04", "P2b AI预评必须挂 YS_AI_PRELIMINARY_SCORE", "present", str(p2b["yellow_signs"]), "YS_AI_PRELIMINARY_SCORE" in p2b["yellow_signs"])

    # Independent verification of P2c RULE-2 live formula against P1 finish_cost & RULE-3 CAD proof
    p1_by_no = {x["part_no"]: x for x in p1["lines"]}
    p2_in_alloc_by_no: Dict[str, Dict[str, Any]] = {}
    p2_input_path = os.path.join(run_dir, "P2", "p2_input.json")
    rule2_mismatch = []
    rule3_invalid: List[str] = []
    if os.path.exists(p2_input_path):
        try:
            p2_in_doc = _load_json(p2_input_path)
            p2_in_alloc_by_no = {
                str(r.get("part_no", "")): r
                for r in (p2_in_doc.get("p2c", {}).get("allocations", []) or [])
                if isinstance(r, dict) and r.get("part_no")
            }
        except Exception as exc:
            rule3_invalid.append(f"corrupt_p2_input_json({exc})")
            p2_in_alloc_by_no = {}
    has_rule3_ys = "YS_ESTIMATED_RULE3_RATIO" in p2c.get("yellow_signs", [])
    for row in p2c["allocations"]:
        p1_it = p1_by_no[row["part_no"]]
        if p1_it["finish_cost"] > 0 and p1_it["mat_cost"] > 0:
            if row["rule"] != "RULE-2":
                rule2_mismatch.append(f"{row['part_no']}(not RULE-2)")
            else:
                exp_s = min(0.95, p1_it["finish_cost"] / p1_it["est_index"])
                s_fn = str(row.get("surface_fn") or "").strip()
                if not s_fn:
                    rule2_mismatch.append(f"{row['part_no']}(missing surface_fn)")
                else:
                    base_w = row.get("base_weights") or {}
                    if float(base_w.get(s_fn, 0.0)) >= 1.0 - 1e-9:
                        rule2_mismatch.append(f"{row['part_no']}(RULE-2自循环:{s_fn})")
                    exp_fn_weight = exp_s + (1.0 - exp_s) * float(base_w.get(s_fn, 0.0))
                    act_s = row["weights"].get(s_fn, 0.0)
                    if abs(exp_fn_weight - act_s) > 1e-4:
                        rule2_mismatch.append(f"{row['part_no']}({s_fn}:{act_s:.4f}!={exp_fn_weight:.4f})")
        if row["rule"] == "RULE-3" and not has_rule3_ys:
            in_row = p2_in_alloc_by_no.get(row["part_no"], {})
            proof_flag = (row.get("has_cad_volume_proof") is True) or (in_row.get("has_cad_volume_proof") is True)
            proof_ref = str(row.get("cad_volume_proof_ref") or in_row.get("cad_volume_proof_ref") or "").strip()
            if not (proof_flag and EVIDENCE_RE.match(proof_ref)):
                rule3_invalid.append(f"{row['part_no']}(missing_ys_or_invalid_cad_proof_ref)")

    _add_assert(assertions, "QA-P2-05", "P2c 表面件100%按RULE-2活公式导出", "0 mismatches", str(rule2_mismatch), not rule2_mismatch)
    _add_assert(assertions, "QA-P2-06", "P2c RULE-3 近似分配黄签留痕或合法可溯源 CAD 体积实证核验", "0 violations", str(rule3_invalid), not rule3_invalid)
    _add_assert(
        assertions,
        "QA-P2-07",
        "P2c 双池与L2子组件守恒=100%",
        "1.0, 1.0, 1.0",
        f"dual={p2c['dual_pool_conservation']}, l2_ci={p2c['l2_ci_sum']}, l2_fi={p2c['l2_fi_sum']}",
        abs(p2c["dual_pool_conservation"] - 1.0) < 1e-6 and abs(p2c["l2_ci_sum"] - 1.0) < 1e-6 and abs(p2c["l2_fi_sum"] - 1.0) < 1e-6,
    )
    bad_fast = [r["fn_id"] for r in p2d["routing"] if not r.get("fmea_s_chain")]
    _add_assert(assertions, "QA-P2-08", "P2d Why->FMEA S 传递链完整", "0 missing", str(bad_fast), not bad_fast)

    p2_leaks = scan_contamination(
        run_dir,
        "P2",
        [json.dumps(p2a, ensure_ascii=False), json.dumps(p2b, ensure_ascii=False), json.dumps(p2c, ensure_ascii=False), json.dumps(p2d, ensure_ascii=False)],
        snapshot,
        p0.get("context", {}),
    )
    _add_assert(assertions, "QA-P2-09", "P2 防污染检查：零历史件号/示例术语/跨运行泄露", "0 leaks", str(p2_leaks), not p2_leaks)

    unjust_vi = [
        f"{d['fn_id']}(VI={d['vi_func']})"
        for d in p2c.get("function_diagnosis", [])
        if float(d.get("vi_func") or 0.0) > 5.0 and not str(d.get("extreme_vi_justification") or "").strip()
    ]
    _add_assert(assertions, "QA-P2-10", "VI > 5.0 极端失配预警拦截(无工程说明不得放行)", "0 unexplained VI>5", str(unjust_vi), not unjust_vi)

    # Independent cross-check: P2b discipline quota + ORG-01 against P1 safety parts
    def _qa_disc(ex: Dict[str, Any]) -> str:
        exp_d = str(ex.get("discipline") or ex.get("domain") or "").strip().upper()
        if exp_d:
            return exp_d
        ru = str(ex.get("role", "") or "").upper()
        for toks, code in (
            (("R1", "RD", "研发"), "RD"),
            (("R2", "ME", "IE", "工艺", "制造"), "ME"),
            (("R3", "QE", "REG", "质量", "法规"), "QE"),
            (("R4", "CE", "成本"), "CE"),
            (("R5", "SALES", "VOC", "市场", "售后"), "SALES"),
        ):
            if any(t in ru for t in toks):
                return code
        return ru or "UNKNOWN"

    d_counts = Counter(_qa_disc(ex) for ex in p2b.get("experts", []))
    p1_safety = {x["part_no"] for x in p1["lines"] if x.get("safety_reg_flag") == "Y"}
    safety_downgrades = []
    for f in p2a.get("functions", []):
        if f.get("is_harmful"):
            continue
        cs = [c for c in f.get("carrier_part_nos", []) if c in p1_safety]
        if cs and (f.get("safety_reg_flag") != "Y" or f.get("is_elim")):
            safety_downgrades.append(f"{f['fn_id']}:{cs}")
    p2_11_ok = (len(d_counts) >= 3 and all(c <= 2 for c in d_counts.values()) and not safety_downgrades)
    _add_assert(
        assertions,
        "QA-P2-11",
        "P2b 学科配额(<=2/域,>=3域)与 ORG-01 跨 P1 安全标识一致性独立复核",
        "valid quota & 0 safety downgrades",
        f"disciplines={dict(d_counts)}, safety_downgrades={safety_downgrades}",
        p2_11_ok,
    )

    ok = all(a["status"] == "PASS" for a in assertions)
    return {
        "phase": "P2",
        "status": "PASS" if ok else "FAIL",
        "assertions": assertions,
        "blocking_errors": [a["rule"] for a in assertions if a["status"] != "PASS"],
        "warnings": [],
        "yellow_signs": p2c.get("yellow_signs", []),
    }


def check_p3(run_dir: str) -> Dict[str, Any]:
    p0 = _load_json(os.path.join(run_dir, "P0", "p0_inspection.json"))
    snapshot = _load_json(os.path.join(run_dir, "P0", "input_snapshot.json"))
    p1 = _load_json(os.path.join(run_dir, "P1", "p1_cost_baseline.json"))
    p36 = _load_json(os.path.join(run_dir, "P3", "p3_6_convergence_pool.json"))
    valid_parts = (
        {x["part_no"] for x in p1["lines"]}
        | {x["l2_sub_id"] for x in p1["lines"]}
        | {str(r.get("part_no", "")).strip() for r in snapshot.get("bom_rows", []) if r.get("part_no")}
        | {p1["assembly_part_no"]}
    )

    assertions: List[Dict[str, Any]] = []
    _upstream_assert(assertions, "QA-P3-00", run_dir, "P2")

    p3_page_files = [
        ("P3-1", "p3_1_first_principles.json"),
        ("P3-2", "p3_2_triz.json"),
        ("P3-3", "p3_3_benchmark.json"),
        ("P3-4", "p3_4_dfma_ecrs.json"),
        ("P3-5", "p3_5_material_bop.json"),
    ]
    loaded_pages: Dict[str, Dict[str, Any]] = {
        code: _load_json(os.path.join(run_dir, "P3", fname))
        for code, fname in p3_page_files
    }
    p2a = _load_json(os.path.join(run_dir, "P2", "p2a_functions.json"))
    p2c = _load_json(os.path.join(run_dir, "P2", "p2c_value_matrix.json"))
    p2d = _load_json(os.path.join(run_dir, "P2", "p2d_fast.json"))
    all_p2_fn_ids = {f["fn_id"] for f in p2a.get("functions", [])}

    page_quota_errors: List[str] = []
    active_pages = 0
    for code, pg in loaded_pages.items():
        st = str(pg.get("status", "ACTIVE")).upper()
        if st == "WAIVED":
            wr = str(pg.get("waiver_reason", "") or "").strip()
            cn = pg.get("checked_against_fast_nodes", [])
            if len(wr) < 10 or not cn or any(n not in all_p2_fn_ids for n in cn) or pg.get("ideas"):
                page_quota_errors.append(f"{code}(invalid WAIVED)")
        elif st == "ACTIVE":
            active_pages += 1
            if len(pg.get("ideas", [])) < 1:
                page_quota_errors.append(f"{code}(<1 idea)")
        else:
            page_quota_errors.append(f"{code}(bad status={st})")

    _add_assert(
        assertions,
        "QA-P3-01",
        "5个方法论页结构完整(活跃>=1条或合法WAIVED)且零淘汰汇入P3-6",
        "0 page errors, 0 dropped",
        f"active={active_pages}, total={p36['total_ideas']}, dropped={p36['dropped_in_divergence']}, errs={page_quota_errors}",
        len(p36["method_stats"]) == 5 and not page_quota_errors and p36["dropped_in_divergence"] == 0,
    )

    bad_parts = []
    bad_ev = []
    missing_teardown_ys = []
    p33 = loaded_pages["P3-3"]
    p33_has_td = p33.get("has_physical_teardown_report", False)
    p33_td_ref = str(p33.get("teardown_source_ref", "") or "").strip()
    p33_ids = {it["idea_id"] for it in p33.get("ideas", [])}
    if str(p33.get("status", "ACTIVE")).upper() == "ACTIVE" and p33_has_td and not p33_td_ref:
        missing_teardown_ys.append("P3-3声明有实件拆解但缺teardown_source_ref")
    for it in p36["ideas"]:
        for tp in it["target_part_nos"]:
            if tp not in valid_parts:
                bad_parts.append(f"{it['idea_id']}:{tp}")
        if not EVIDENCE_RE.match(str(it.get("evidence_source", ""))) or not it.get("saving_derivation"):
            bad_ev.append(it["idea_id"])
        if it["idea_id"] in p33_ids and not p33_has_td and "YS_NO_TEARDOWN_TRUTH" not in it.get("yellow_signs", []):
            missing_teardown_ys.append(it["idea_id"])

    _add_assert(assertions, "QA-P3-02", "创意目标件号100%真实存在于P1 BOM", "0 unknown", str(bad_parts), not bad_parts)
    _add_assert(assertions, "QA-P3-03", "全部创意具备降幅推导公式与合法溯源", "0 missing", str(bad_ev), not bad_ev)
    _add_assert(assertions, "QA-P3-04", "无实件拆解报告时 P3-3 必挂 YS_NO_TEARDOWN_TRUTH", "0 missing", str(missing_teardown_ys), not missing_teardown_ys)

    leaf_cnt = len(p0.get("target_group", {}).get("leaf_parts", []))
    elim_set = set(p2a.get("elim_pool_ids", []))
    t_waivers = p36.get("target_waivers", {})
    low_cov = []
    for tgt in p36.get("required_targets", []):
        clusters = {
            qa_normalize_mutex_cluster_key(it)
            for it in p36["ideas"]
            if tgt in it.get("target_fn_ids", []) and not it.get("stage1_redline_test_fixture")
        }
        min_req = 1 if (leaf_cnt <= 8 or tgt in elim_set) else 2
        if len(clusters) < min_req:
            tw = t_waivers.get(tgt)
            if tw and tw.get("status") == "NO_VIABLE_SOLUTION_WAIVER" and len(str(tw.get("reason", "")).strip()) >= 10:
                continue
            low_cov.append(f"{tgt}({len(clusters)}<{min_req})")
    _add_assert(assertions, "QA-P3-05", "全部 LV/ELIM/H 靶点独立簇自适应覆盖达标", "0 under-covered", str(low_cov), not low_cov)

    fn_channel_map = {d["fn_id"]: d["channel"] for d in p2c.get("function_diagnosis", [])}
    harmful_set = set(p2a.get("harmful_ids", []))
    p2d_ids = {r["fn_id"] for r in p2d.get("routing", [])}
    part_to_fns = {
        row["part_no"]: {fid for fid, w in row.get("weights", {}).items() if float(w) > 1e-9}
        for row in p2c.get("allocations", [])
    }
    harm_carriers = {
        f["fn_id"]: set(f.get("carrier_part_nos", []))
        for f in p2a.get("functions", [])
        if f.get("is_harmful")
    }
    snap_by_no = {str(r.get("part_no", "")).strip(): r for r in snapshot.get("bom_rows", []) if r.get("part_no")}

    # Independent check of structured reasoning_matrix, 4-level lineage, P2c intersection, and Anti-Phantom-Feature
    schema_req = P3_REASONING_REQUIRED_KEYS
    reasoning_ids_by_page: Dict[str, Set[str]] = {}
    p3_08_failures: List[str] = []
    for code, pg in loaded_pages.items():
        if str(pg.get("status", "ACTIVE")).upper() == "WAIVED":
            reasoning_ids_by_page[code] = set()
            continue
        rm = pg.get("reasoning_matrix")
        if not isinstance(rm, list) or not rm:
            p3_08_failures.append(f"{code}:empty_reasoning_matrix")
            reasoning_ids_by_page[code] = set()
            continue
        rids: Set[str] = set()
        for idx, ent in enumerate(rm):
            if not isinstance(ent, dict) or not schema_req[code].issubset(ent.keys()):
                p3_08_failures.append(f"{code}:rm[{idx}]_bad_schema")
            else:
                rids.add(str(ent["reasoning_id"]).strip())
        reasoning_ids_by_page[code] = rids

    idea_to_page: Dict[str, str] = {}
    for code, pg in loaded_pages.items():
        for it in pg.get("ideas", []):
            idea_to_page[it["idea_id"]] = code

    calc_failures: List[str] = []
    protect_failures: List[str] = []
    for it in p36["ideas"]:
        iid = it["idea_id"]
        sav = float(it.get("estimated_saving_pct", 0.0))
        t_parts = list(it.get("target_part_nos", []))
        try:
            calc_val, ci_cap = qa_verify_calc(it.get("saving_derivation", ""), p1, snapshot, t_parts)
            if sav > 0:
                tol = max(0.05 * abs(calc_val), 0.0015)
                if calc_val <= 0 or abs(sav - calc_val) > tol or sav > ci_cap + 1e-6:
                    calc_failures.append(f"{iid}(est={sav:.4f},calc={calc_val:.4f},cap={ci_cap:.4f})")
            elif calc_val > 0.0015:
                calc_failures.append(f"{iid}(nonpos={sav:.4f},calc={calc_val:.4f})")
        except Exception as exc:
            calc_failures.append(f"{iid}({exc})")

        t_fns = list(it.get("target_fn_ids", []))
        pg_code = idea_to_page.get(iid, "")
        r_ref = str(it.get("derived_from_reasoning_id", "") or "").strip()
        src_ch = str(it.get("source_p2_channel", "") or "").strip()
        f_ref = str(it.get("fast_route_ref", "") or "").strip()
        b_anc = str(it.get("bom_feature_anchor", "") or "").strip()
        if (
            not src_ch
            or not f_ref
            or not b_anc
            or r_ref not in reasoning_ids_by_page.get(pg_code, set())
            or not any(fid in f_ref for fid in t_fns if fid in p2d_ids)
            or not str(it.get("offsetting_cost_risk", "") or "").strip()
        ):
            p3_08_failures.append(f"{iid}:ungrounded_or_missing_risk")

        exp_parts: Set[str] = set(t_parts)
        for tp in t_parts:
            for ln in qa_subtree_lines(tp, p1, snapshot):
                exp_parts.add(ln["part_no"])
        for fid in t_fns:
            if fid in harmful_set:
                if not (exp_parts & harm_carriers.get(fid, set())):
                    p3_08_failures.append(f"{iid}:no_harmful_overlap({fid})")
            elif not any(fid in part_to_fns.get(ep, set()) for ep in exp_parts):
                p3_08_failures.append(f"{iid}:no_p2c_overlap({fid})")

        desc_txt = str(it.get("description", "") or "")
        bom_items = [snap_by_no[ep] for ep in exp_parts if ep in snap_by_no]
        p1_items = [ln for ln in p1.get("lines", []) if ln["part_no"] in exp_parts]
        if re.search(r"(?:取消|去|去除|砍掉|砍除|省去).{0,12}(?:电泳|镀[银锡锌镍]?|三防漆|Logo|喷漆|喷粉|阳极氧化|达克罗)", desc_txt, re.I):
            if not (any(str(b.get("finish_intent", "") or "").strip() not in ("", "无") for b in bom_items) or any(float(x.get("finish_cost", 0.0) or 0.0) > 0 for x in p1_items)):
                p3_08_failures.append(f"{iid}:phantom_finish_removal")
        if re.search(r"(?:取消|去除|省去|砍掉).{0,10}(?:装饰|饰条|铭牌|标识|贴膜|纹理|嵌件|织物)", desc_txt):
            blob = " ".join(f"{b.get('part_name','')} {b.get('finish_intent','')} {b.get('function_hint','')} {b.get('note','')}" for b in bom_items)
            if not any(tok in blob for tok in ("装饰", "饰条", "铭牌", "标识", "贴膜", "纹理", "嵌件", "织物")):
                p3_08_failures.append(f"{iid}:phantom_decor_or_trim")
        if re.search(r"(?:减少|砍|取消|削减|精简|降低).{0,8}(?:焊点|点焊|RSW)", desc_txt, re.I) and bom_items:
            if not any(float(b.get("weld_count") or 0.0) > 0 or b.get("process_family") == "welding" for b in bom_items):
                p3_08_failures.append(f"{iid}:phantom_weld_removal")
        if re.search(r"(微发泡|MuCell|注塑减薄|双色注塑|热流道)", desc_txt, re.I) and bom_items:
            if all(b.get("make_or_buy") == "外购BOP" for b in bom_items):
                p3_08_failures.append(f"{iid}:phantom_molding_on_bop")

        non_harm = [f for f in t_fns if f not in harmful_set]
        is_redline_fix = bool(
            it.get("stage1_redline_test_fixture")
            or it.get("stage1_override") == "REJECT"
            or it.get("uncompensated_safety_thinning")
            or it.get("frozen_hardpoint_violation")
            or it.get("regulation_violation")
        )
        if (
            (src_ch == "PROTECT" or (non_harm and all(fn_channel_map.get(f) == "PROTECT" for f in non_harm)))
            and sav > 0
            and not is_redline_fix
        ):
            if (
                it.get("action_type") not in QA_ALLOWED_PROTECT_ACTIONS
                or QA_PROTECT_DEGRADE_RE.search(desc_txt)
                or not str(it.get("functional_equivalence_proof", "") or "").strip()
            ):
                protect_failures.append(f"{iid}(action={it.get('action_type')})")

    _add_assert(assertions, "QA-P3-07", "独立AST机算复核 CALC: 降幅偏差<=max(5%,0.15%pt) 且 <= 目标零件CI上限", "0 mismatches", str(calc_failures), not calc_failures)
    _add_assert(assertions, "QA-P3-08", "独立核验五维结构化推理、四级因果血缘、P2c防蹭靶点与Anti-Phantom-Feature", "0 violations", str(p3_08_failures), not p3_08_failures)
    _add_assert(assertions, "QA-P3-09", "PROTECT(VI>1.25)高价值保护通道硬锁：仅许良率/工艺效率+等效证明且禁性能降规", "0 violations", str(protect_failures), not protect_failures)

    # QA-P3-10: WAIVED <= 2, explicit B+C provenance, Material cost direction, TRIZ #31 / DFMA contradictions
    p3_10_errs: List[str] = []
    waived_cnt = sum(1 for pg in loaded_pages.values() if str(pg.get("status", "ACTIVE")).upper() == "WAIVED")
    if waived_cnt > 2:
        p3_10_errs.append(f"excessive_waived_pages({waived_cnt}>2)")
    safety_parts_p3 = {
        str(r.get("part_no", "")).strip()
        for r in snapshot.get("bom_rows", [])
        if str(r.get("part_no", "")).strip()
        and (str(r.get("safety_reg_flag", "")).strip().upper() == "Y" or str(r.get("safety_critical", "")).strip() == "是")
    }
    p32_pg = loaded_pages.get("P3-2", {})
    p32_rm = p32_pg.get("reasoning_matrix", []) if str(p32_pg.get("status", "")).upper() == "ACTIVE" else []
    for ent in p32_rm:
        if re.search(r"#\s*31\b", str(ent.get("inventive_principle_no_and_name", ""))):
            rid_32 = str(ent.get("reasoning_id", "")).strip()
            blob = f"{ent.get('target_or_harmful_node','')} {ent.get('trimmed_part_and_new_carrier_or_improving_worsening_params','')}"
            linked_saf = any(
                it.get("derived_from_reasoning_id") == rid_32 and (set(it.get("target_part_nos", [])) & safety_parts_p3)
                for it in p32_pg.get("ideas", [])
            )
            if linked_saf or any(sp in blob for sp in safety_parts_p3):
                p3_10_errs.append(f"triz31_on_safety_part({ent.get('reasoning_id')})")
    p34_rm = loaded_pages.get("P3-4", {}).get("reasoning_matrix", []) if str(loaded_pages.get("P3-4", {}).get("status", "")).upper() == "ACTIVE" else []
    for ent in p34_rm:
        act_e = str(ent.get("ecrs_action", "")).strip()
        qs = [str(ent.get(k, "")).strip() for k in ("q1_motion", "q2_diff_material", "q3_service", "q4_reg_boundary")]
        if (act_e == "E" and "Y" in qs) or (act_e == "C" and qs[0] == "Y"):
            p3_10_errs.append(f"dfma_ecrs_contradiction({ent.get('reasoning_id')})")
    mats_dict = QA_COST_DICT.get("materials", {})
    for it in p36["ideas"]:
        iid = it["idea_id"]
        if not str(it.get("bc_cost_grade", "") or "").strip() or not str(it.get("bc_cost_source", "") or "").strip():
            p3_10_errs.append(f"missing_bc_provenance({iid})")
        sav = float(it.get("estimated_saving_pct", 0.0) or 0.0)
        if sav > 0 and not it.get("stage1_redline_test_fixture"):
            bom_mats = [str(snap_by_no.get(tp, {}).get("material_grade", "")).strip() for tp in it.get("target_part_nos", []) if tp in snap_by_no]
            base_prices = [float(mats_dict[m][0]) for m in bom_mats if m in mats_dict]
            if base_prices:
                min_bp = min(base_prices)
                desc_t = str(it.get("description", "") or "")
                for mk, mv in mats_dict.items():
                    if float(mv[0]) > min_bp * 1.15 and re.search(rf"(?:改用|切换为|替换为|升级为|转为|->|→)\s*{re.escape(mk)}", desc_t, re.I):
                        if float(it.get("offsetting_cost_pct") or 0.0) <= 0.0:
                            p3_10_errs.append(f"material_direction_unoffset({iid}->{mk})")
    _add_assert(assertions, "QA-P3-10", "P3 B+C显式来源、豁免<=2页、材料切换方向与TRIZ/DFMA语义核验", "0 violations", str(p3_10_errs), not p3_10_errs)

    p3_texts = [json.dumps(p36, ensure_ascii=False)]
    for pf in ("p3_1_first_principles.json", "p3_2_triz.json", "p3_3_benchmark.json", "p3_4_dfma_ecrs.json", "p3_5_material_bop.json"):
        fp_p = os.path.join(run_dir, "P3", pf)
        if os.path.isfile(fp_p):
            p3_texts.append(json.dumps(_load_json(fp_p), ensure_ascii=False))
    p3_leaks = scan_contamination(run_dir, "P3", p3_texts, snapshot, p0.get("context", {}))
    _add_assert(assertions, "QA-P3-06", "P3 防污染检查：零历史件号/示例术语/跨运行泄露", "0 leaks", str(p3_leaks), not p3_leaks)

    ok = all(a["status"] == "PASS" for a in assertions)
    all_ys = sorted({ys for it in p36["ideas"] for ys in it.get("yellow_signs", [])})
    return {
        "phase": "P3",
        "status": "PASS" if ok else "FAIL",
        "assertions": assertions,
        "blocking_errors": [a["rule"] for a in assertions if a["status"] != "PASS"],
        "warnings": [],
        "yellow_signs": all_ys,
    }


def check_p4(run_dir: str, final_dir: Optional[str]) -> Dict[str, Any]:
    p0 = _load_json(os.path.join(run_dir, "P0", "p0_inspection.json"))
    snapshot = _load_json(os.path.join(run_dir, "P0", "input_snapshot.json"))
    p1 = _load_json(os.path.join(run_dir, "P1", "p1_cost_baseline.json"))
    p4_full = _load_json(os.path.join(run_dir, "P4", "p4_full_evaluation_incl_reject.json"))
    p4_fmea = _load_json(os.path.join(run_dir, "P4", "p4_fmea_baseline.json"))

    if not final_dir:
        man_auto = os.path.join(run_dir, "P4", "final_manifest.json")
        if os.path.isfile(man_auto):
            man_obj_a = _load_json(man_auto)
            deliv_x = (man_obj_a.get("deliverables") or {}).get("xlsx", "")
            if deliv_x:
                final_dir = os.path.dirname(deliv_x)

    assertions: List[Dict[str, Any]] = []
    _upstream_assert(assertions, "QA-P4-00", run_dir, "P3")
    weights = p4_full["weights"]
    weights_exact = (
        len(weights) == 5
        and all(abs(float(w) - fw) <= 1e-6 for w, fw in zip(weights, QA_FROZEN_WEIGHTS))
    )
    _add_assert(assertions, "QA-P4-01", f"五维冻结权重严格等于 {QA_FROZEN_WEIGHTS} 且 BASELINE=3.00", f"weights={QA_FROZEN_WEIGHTS}, base=3.0", f"weights={weights}, base={p4_full['baseline']['weighted_score']}", weights_exact and p4_full["baseline"]["weighted_score"] == 3.0)

    # Independent re-verification of Stage 1 redline rules
    safety_parts = {x["part_no"] for x in p1["lines"] if x.get("safety_reg_flag") == "Y"}
    redlines = p0["context"].get("mandatory_redlines", "")
    redline_leaks = []
    score_mismatches = []
    for r in p4_full["evaluations"]:
        exp_gate, _ = qa_evaluate_stage1_redline(r, safety_parts, redlines)
        if exp_gate == "REJECT" and (r["stage1_gate"] != "REJECT" or r["weighted_score"] != 0.0):
            redline_leaks.append(r["idea_id"])
        if r["stage1_gate"] == "PASS":
            calc_w = round(sum(s * w for s, w in zip(r["scores"], weights)), 4)
            if abs(calc_w - r["weighted_score"]) > 1e-4:
                score_mismatches.append(r["idea_id"])

    _add_assert(assertions, "QA-P4-02", "独立红线重算：违规方案100%拦为REJECT且计0分", "0 leaks", str(redline_leaks), not redline_leaks)
    _add_assert(assertions, "QA-P4-03", "五维加权分与SUMPRODUCT精确一致", "0 mismatches", str(score_mismatches), not score_mismatches)

    p2d = _load_json(os.path.join(run_dir, "P2", "p2d_fast.json"))
    p2d_by_fn = {r["fn_id"]: r for r in p2d.get("routing", [])}
    bad_rpn = []
    for f in p4_fmea["fmea_rows"]:
        s_v, o_v, d_v = int(f["S"]), int(f["O"]), int(f["D"])
        exp_ap = qa_official_aiag_vda_ap(s_v, o_v, d_v)
        exp_spg = qa_safety_policy_gate(s_v, o_v)
        exp_eff = "H" if (exp_ap == "H" or exp_spg != "—") else exp_ap
        fn_toks = [x.strip() for x in str(f.get("fn_id", "")).split("/") if x.strip()]
        p2d_why = " | ".join(p2d_by_fn[fk].get("fmea_s_chain", "") for fk in fn_toks if fk in p2d_by_fn)
        why_min_s = qa_extract_why_min_s(f"{f.get('why_chain', '')} ; {p2d_why}")
        ys_str = str(f.get("yellow_sign") or "")
        ys_required = bool(ys_str) and ("YS_NO_TEST_TRUTH" in ys_str or (f.get("has_test_verification") is True and bool(str(f.get("test_verification_ref", "") or "").strip())))
        od_unverified_cheat = (s_v >= 9 and "YS_NO_TEST_TRUTH" in ys_str and o_v <= 2 and d_v <= 2)
        post_o = int(f.get("post_O", o_v))
        post_d = int(f.get("post_D", d_v))
        post_cheat = ("YS_NO_TEST_TRUTH" in ys_str) and (post_o < o_v or post_d < d_v)
        if (
            f["rpn"] != s_v * o_v * d_v
            or not ys_required
            or od_unverified_cheat
            or post_cheat
            or f.get("ap_level") != exp_ap
            or f.get("safety_policy_gate") != exp_spg
            or f.get("effective_gate_level") != exp_eff
            or (why_min_s is not None and s_v < why_min_s)
        ):
            bad_rpn.append(f["fmea_id"])
    _add_assert(assertions, "QA-P4-04", "FMEA Why S继承、RPN=S*O*D、官方AIAG-VDA AP(含S>=9 O/D护栏)、改善前/后禁未测降档及YS_NO_TEST_TRUTH留痕", "0 invalid", str(bad_rpn), not bad_rpn)

    manifest: Dict[str, Any] = {}
    if final_dir:
        manifest_p = os.path.join(run_dir, "P4", "final_manifest.json")
        has_manifest = os.path.exists(manifest_p)
        manifest = _load_json(manifest_p) if has_manifest else {}
        xlsx_p = manifest.get("deliverables", {}).get("xlsx", "")
        md_p = manifest.get("deliverables", {}).get("md", "")
        abs_final_dir = os.path.abspath(final_dir)
        in_final_dir = (
            bool(xlsx_p)
            and bool(md_p)
            and os.path.normcase(os.path.abspath(os.path.dirname(xlsx_p))) == os.path.normcase(abs_final_dir)
            and os.path.normcase(os.path.abspath(os.path.dirname(md_p))) == os.path.normcase(abs_final_dir)
        )
        names_ok = (
            bool(xlsx_p)
            and bool(md_p)
            and bool(FINAL_FILE_RE.match(os.path.basename(xlsx_p)))
            and bool(FINAL_FILE_RE.match(os.path.basename(md_p)))
            and os.path.basename(xlsx_p)[:-5] == os.path.basename(md_p)[:-3]
        )
        has_all = has_manifest and in_final_dir and names_ok and os.path.exists(xlsx_p) and os.path.exists(md_p)
        _add_assert(
            assertions,
            "QA-P4-05",
            "终版 YYYYMMDD_<零部件>_v<X.Y>.(xlsx|md) 成对落盘且 P4/final_manifest.json 齐全",
            "True",
            f"manifest={has_manifest}, in_dir={in_final_dir}, pair_exist={os.path.exists(xlsx_p) and os.path.exists(md_p)}, name_ok={names_ok}",
            has_all,
        )

        # Physical isolation check: final_dir directly stores ONLY compliant YYYYMMDD_<name>_vX.Y.(xlsx|md) files
        bad_entries: List[str] = []
        if os.path.isdir(abs_final_dir):
            for fname in os.listdir(abs_final_dir):
                if fname.startswith("~$"):
                    continue
                fpath = os.path.join(abs_final_dir, fname)
                if not os.path.isfile(fpath) or not FINAL_FILE_RE.match(fname):
                    bad_entries.append(fname)
        else:
            bad_entries.append("(final_dir_missing)")
        _add_assert(assertions, "QA-P4-07", "outputs/final/ 与过程产物物理隔离(仅含规范命名交付文件)", "[]", str(sorted(bad_entries)), not bad_entries)

        if has_all:
            wb = openpyxl.load_workbook(xlsx_p, data_only=False)
            required_sheets = (SUMMARY_SHEET_NAME, TRACE_SHEET_NAME)
            has_all_sheets = all(sname in wb.sheetnames for sname in required_sheets)
            reject_or_drop_cells: List[str] = []
            bad_toks: List[str] = []
            bom_mismatch: List[str] = []
            risk_missing: List[str] = []
            currency_leaks: List[str] = []
            anchor_violations: List[str] = []
            row_count = 0
            s1_prop_codes: List[str] = []
            s2_prop_codes: Set[str] = set()
            s1_comp_missing: List[str] = []
            s1_bc_remark_issues: List[str] = []
            s1_forbidden_hits: List[str] = []
            s1_headers_actual: List[str] = []
            s1_hdr_height = 0.0
            has_estimated_bc_in_s1 = False

            def _scan_bare_usd(raw_s: str, loc: str) -> None:
                if not raw_s:
                    return
                if raw_s.startswith("="):
                    return
                cleaned = re.sub(r"\(原\$[^)]+\)", "", raw_s)
                if re.search(r"(?:USD\s*\$?\s*|US\$\s*|\$)\s*\d", cleaned, re.I):
                    currency_leaks.append(f"{loc}:{raw_s[:40]}")

            if not has_all_sheets:
                _add_assert(
                    assertions,
                    "QA-P4-06",
                    "双Sheet(人审汇总12列+全量溯源29列)结构完整且含0条REJECT/DROP/暂缓淘汰及0公式错误",
                    f"sheets={list(required_sheets)}",
                    str(wb.sheetnames),
                    False,
                )
            else:
                ws1 = wb[SUMMARY_SHEET_NAME]
                s1_headers_actual = [str(ws1.cell(6, c).value or "").strip() for c in range(1, 13)]
                s1_hdr_height = float(ws1.row_dimensions[6].height or 0.0)
                if ws1.max_column != 12 or s1_headers_actual != SUMMARY_EXPECTED_HEADERS:
                    s1_forbidden_hits.append(f"headers_mismatch(cols={ws1.max_column}):{s1_headers_actual}")
                if s1_hdr_height < 28.0:
                    s1_forbidden_hits.append(f"row6_height={s1_hdr_height}<28")
                for h_txt in s1_headers_actual:
                    for forb in SUMMARY_FORBIDDEN_HEADERS:
                        if forb in h_txt:
                            s1_forbidden_hits.append(f"hdr:{forb}")
                for r_i, s1_row in enumerate(ws1.iter_rows(min_row=1, max_row=ws1.max_row, max_col=ws1.max_column, values_only=True), start=1):
                    for c_i, val in enumerate(s1_row, start=1):
                        sval = str(val or "")
                        if any(t in sval for t in BAD_EXCEL_TOKENS) or any(fn in sval for fn in BANNED_EXCEL_FUNCS):
                            bad_toks.append(f"S1!R{r_i}C{c_i}:{sval}")
                        _scan_bare_usd(sval, f"S1!R{r_i}C{c_i}")
                        if r_i >= 7 and c_i != 11:
                            if re.search(r"\b(?:REJECT|DROP|HOLD_BACKUP|BASELINE)\b", sval) or "audit_trail" in sval or "gate_report" in sval:
                                s1_forbidden_hits.append(f"S1!R{r_i}C{c_i}:{sval[:30]}")
                    if r_i >= 7:
                        p_code = str(s1_row[0] or "").strip()
                        if p_code:
                            s1_prop_codes.append(p_code)
                            comp_nm = str(s1_row[1] or "").strip()
                            part_nm = str(s1_row[2] or "").strip()
                            if not comp_nm or not part_nm:
                                s1_comp_missing.append(p_code)
                            bc_num = s1_row[6] if len(s1_row) > 6 else 0.0
                            try:
                                bc_val = float(bc_num or 0.0)
                            except Exception:
                                bc_val = 0.0
                            rem_txt = str(s1_row[11] or "").strip() if len(s1_row) > 11 else ""
                            is_quoted_bc = ("【供应商/试验室正式报价】" in rem_txt) or ("【正式报价】" in rem_txt)
                            has_tag = is_quoted_bc or ("【预估数据-待核价】" in rem_txt) or ("【零新增投入】" in rem_txt)
                            has_sav_note = ("单车降本" in rem_txt) or ("待采购提供基准单价" in rem_txt)
                            if not rem_txt or not has_tag or not has_sav_note:
                                s1_bc_remark_issues.append(f"{p_code}(missing_remark_tags)")
                            if "【预估数据-待核价】" in rem_txt:
                                has_estimated_bc_in_s1 = True
                            elif bc_val > 0 and not is_quoted_bc:
                                s1_bc_remark_issues.append(f"{p_code}(bc={bc_val}>0_not_quoted_or_est)")

                ws = wb[TRACE_SHEET_NAME]
                col_ok = ws.max_column == 29
                w_cells = [ws.cell(3, 5 + i).value for i in range(5)]
                w_ok = all(isinstance(v, (int, float)) for v in w_cells) and abs(sum(w_cells) - 1.0) < 1e-6
                base_ok = ws.cell(4, 2).value == "BASELINE" and [ws.cell(4, 5 + i).value for i in range(5)] == [3, 3, 3, 3, 3]

                for r_i, row in enumerate(ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=29, values_only=True), start=1):
                    for c_i, val in enumerate(row, start=1):
                        sval = str(val or "")
                        if any(t in sval for t in BAD_EXCEL_TOKENS) or any(fn in sval for fn in BANNED_EXCEL_FUNCS):
                            bad_toks.append(sval)
                        _scan_bare_usd(sval, f"S2!R{r_i}C{c_i}")

                p36 = _load_json(os.path.join(run_dir, "P3", "p3_6_convergence_pool.json"))
                p4_short = _load_json(os.path.join(run_dir, "P4", "p4_merged_shortlist.json"))
                ideas_by_id = {it["idea_id"]: it for it in p36["ideas"]}
                short_by_id = {r["idea_id"]: r for r in p4_short.get("shortlisted", [])}
                valid_yes_props = {
                    r["proposal_code"]
                    for r in p4_short.get("shortlisted", [])
                    if str(r.get("final_decision", "")).strip().upper().startswith("YES")
                    and float(r.get("weighted_score", 0.0)) >= 3.50
                }
                resolve_bom = qa_build_bom_hierarchy_resolver(snapshot, p1)
                fmea_by_id = {f["fmea_id"]: f for f in p4_fmea["fmea_rows"]}
                valid_fmea_ids = set(fmea_by_id.keys())

                for row in ws.iter_rows(min_row=7, max_row=ws.max_row, max_col=29, values_only=True):
                    prop_col = str(row[0] or "").strip()
                    idea_id = str(row[1] or "").strip()
                    if prop_col.startswith("§C") or not prop_col or not idea_id:
                        break
                    s2_prop_codes.add(prop_col)
                    row_count += 1
                    status_col = str(row[11] or "")
                    dec_upper = status_col.strip().upper()
                    if (
                        "REJECT" in dec_upper
                        or dec_upper.startswith("DROP")
                        or "DROP (" in dec_upper
                        or "暂缓" in status_col
                        or "淘汰" in status_col
                    ):
                        reject_or_drop_cells.append(f"{idea_id}({status_col})")
                    sr_obj = short_by_id.get(idea_id)
                    if not sr_obj:
                        reject_or_drop_cells.append(f"{idea_id}(not_in_shortlist)")
                    else:
                        s_dec = str(sr_obj.get("final_decision", "")).strip().upper()
                        w_sc = float(sr_obj.get("weighted_score", 0.0))
                        if s_dec.startswith("YES") and w_sc < 3.50:
                            reject_or_drop_cells.append(f"{idea_id}(YES_below_3.5:{w_sc})")
                        if s_dec.startswith("MERGE") and (w_sc < 3.00 or sr_obj.get("proposal_code") not in valid_yes_props):
                            reject_or_drop_cells.append(f"{idea_id}(unanchored_MERGE:{sr_obj.get('proposal_code')})")

                    # QA-P4-09: verify L1->... BOM hierarchy matches independent traversal
                    col_m = str(row[12] or "").strip()
                    idea_obj = ideas_by_id.get(idea_id)
                    if not idea_obj:
                        bom_mismatch.append(f"{idea_id}(unknown_id)")
                    else:
                        uniq_parts = list(dict.fromkeys(idea_obj.get("target_part_nos", [])))
                        exp_cell = qa_format_component_paths_cell([resolve_bom(tp) for tp in uniq_parts])
                        lines_ok = bool(col_m) and all(
                            ln.startswith("L1:") or bool(re.match(r"^\d+\)\s*L1:", ln))
                            for ln in col_m.splitlines()
                        )
                        if not lines_ok or col_m != exp_cell:
                            bom_mismatch.append(f"{idea_id}(path_mismatch)")

                    # QA-P4-10: verify merged FMEA risk fields (Cols N..T) & provenance/YS/W..AC non-empty + exact FMEA intersection
                    missing_cols = [idx + 14 for idx, v in enumerate(row[13:29]) if v is None or str(v).strip() == ""]
                    fmea_tokens = [x.strip() for x in str(row[13] or "").splitlines() if x.strip()]
                    unknown_fmea = [fid for fid in fmea_tokens if fid not in valid_fmea_ids]
                    cross_mismatch_fmea: List[str] = []
                    matched_fmea_objs: List[Dict[str, Any]] = []
                    if idea_obj:
                        i_fns = set(idea_obj.get("target_fn_ids", []))
                        i_parts = list(idea_obj.get("target_part_nos", []))
                        for fid in fmea_tokens:
                            fm_obj = fmea_by_id.get(fid)
                            if not fm_obj:
                                continue
                            matched_fmea_objs.append(fm_obj)
                            if idea_id in (fm_obj.get("linked_idea_ids") or []):
                                continue
                            fm_fns = {x.strip() for x in str(fm_obj.get("fn_id", "")).split("/") if x.strip()}
                            carrier = str(fm_obj.get("carrier", ""))
                            part_hit = any(tp and tp in carrier for tp in i_parts)
                            if not (i_fns & fm_fns) and not part_hit:
                                cross_mismatch_fmea.append(fid)
                    if sr_obj and idea_obj:
                        try:
                            p4_cm = str(p1.get("cost_mode", "COST_L3")).strip()
                            p4_base_c = (p1.get("total_anchor_cny") or p1.get("est_index_sum")) if p4_cm in TRACK_A_MODES else None
                            p4_q = float(p0.get("context", {}).get("annual_volume_q") or 0.0)
                            p4_mpb = float(p0.get("context", {}).get("max_payback_months") or 12.0)
                            qa_validate_scoring_anchors(
                                sr_obj,
                                idea_obj,
                                matched_fmea_objs,
                                cost_mode=p4_cm,
                                baseline_unit_cost_cny=float(p4_base_c) if p4_base_c is not None else None,
                                annual_volume_q=p4_q,
                                max_payback_months=p4_mpb,
                            )
                        except ValueError as ve:
                            anchor_violations.append(str(ve))
                    if missing_cols or not fmea_tokens or unknown_fmea or cross_mismatch_fmea:
                        risk_missing.append(
                            f"{idea_id}(cols={missing_cols},unk={unknown_fmea},cross={cross_mismatch_fmea})"
                        )

                exp_cnt = manifest.get("final_shortlisted_count", -1)
                p4_06_ok = (
                    col_ok
                    and w_ok
                    and base_ok
                    and row_count > 0
                    and row_count == exp_cnt
                    and not reject_or_drop_cells
                    and not bad_toks
                )
                _add_assert(
                    assertions,
                    "QA-P4-06",
                    "双Sheet(人审12列+溯源29列)结构完整且含0条REJECT/DROP/暂缓淘汰及0公式错误",
                    f"2 sheets, S2 cols=29, rows={exp_cnt}, 0 rej/drop/暂缓淘汰, 0 err",
                    f"col_ok={col_ok}(max={ws.max_column}), w_ok={w_ok}, base_ok={base_ok}, rows={row_count}, bad={reject_or_drop_cells}, err={bad_toks}",
                    p4_06_ok,
                )
                _add_assert(assertions, "QA-P4-09", "终版每条提案含BOM递归生成的完整L1→...组件路径", "0 mismatches", str(bom_mismatch), not bom_mismatch)
                _add_assert(assertions, "QA-P4-10", "终版每条提案精准绑定FMEA风险行(linked_idea_ids/零件/功能交集)且29列全非空", "0 missing/unknown/cross-part", str(risk_missing), not risk_missing)

                # QA-P4-12: Verify final .md Part 1 & Part 2 tables match .xlsx & zero REJECT/DROP/暂缓/淘汰
                with open(md_p, "r", encoding="utf-8") as fp_md:
                    md_raw = fp_md.read()
                _scan_bare_usd(md_raw, "FINAL_MD")
                md_lines = md_raw.splitlines()
                sec = "NONE"
                md_p1_rows = 0
                md_data_rows = 0
                md_bad_rows: List[str] = []
                for ln in md_lines:
                    if ln.startswith("## 一、"):
                        sec = "P1"
                        continue
                    if ln.startswith("## 附录"):
                        sec = "P2"
                        continue
                    if ln.startswith("## ") or ln.startswith("### "):
                        sec = "OTHER"
                        continue
                    if sec == "P1":
                        if re.search(r"\b(?:REJECT|DROP|HOLD_BACKUP|BASELINE)\b", ln) or "audit_trail" in ln or "gate_report" in ln:
                            s1_forbidden_hits.append(f"MD_P1:{ln[:40]}")
                        if ln.startswith("| 提案包编号 |"):
                            for forb in SUMMARY_FORBIDDEN_HEADERS:
                                if forb in ln:
                                    s1_forbidden_hits.append(f"MD_P1_HDR:{forb}")
                            continue
                        if ln.startswith("|---") or not ln.startswith("|"):
                            continue
                        md_p1_rows += 1
                        if any(tok in ln.upper() for tok in ("REJECT", "DROP")) or "暂缓" in ln or "淘汰" in ln:
                            md_bad_rows.append(ln.strip())
                    elif sec == "P2":
                        if ln.startswith("| 提案包编号 |") or ln.startswith("|---"):
                            continue
                        if ln.startswith("|"):
                            md_data_rows += 1
                            cells = re.split(r"(?<!\\)\|", ln)
                            status_md = cells[12] if len(cells) > 12 else ln
                            if any(tok in status_md.upper() for tok in ("REJECT", "DROP")) or "暂缓" in status_md or "淘汰" in status_md:
                                md_bad_rows.append(status_md.strip())
                        elif not ln.startswith("- **过程隔离索引**") and (
                            any(tok in ln.upper() for tok in ("REJECT", "DROP")) or "暂缓" in ln or "淘汰" in ln
                        ):
                            md_bad_rows.append(ln.strip())
                    elif not ln.startswith("- **过程隔离索引**") and (
                        any(tok in ln.upper() for tok in ("REJECT", "DROP")) or "暂缓" in ln or "淘汰" in ln
                    ):
                        md_bad_rows.append(ln.strip())
                _add_assert(
                    assertions,
                    "QA-P4-12",
                    "终版 .md 溯源表行数与 .xlsx 严格一致且零 REJECT/DROP/暂缓/淘汰",
                    f"md_rows={row_count}, 0 bad",
                    f"md_rows={md_data_rows}, bad={md_bad_rows}",
                    md_data_rows == row_count and not md_bad_rows,
                )
                _add_assert(
                    assertions,
                    "QA-P4-13",
                    "终版双Sheet工作簿与 .md 统一人民币(CNY)口径（零未换算裸美元 token）",
                    "0 bare USD tokens",
                    str(currency_leaks),
                    not currency_leaks,
                )
                _add_assert(
                    assertions,
                    "QA-P4-14",
                    "客观评分锚点复核：高危未实测(S>=9/AP-H+YS_NO_TEST_TRUTH)禁打风控5/5且降本打分匹配降幅",
                    "0 violations",
                    str(anchor_violations),
                    not anchor_violations,
                )
                _add_assert(
                    assertions,
                    "QA-P4-15",
                    "人审汇总页(Sheet 1)与.md第一部分严守12列表头(含专家评审意见/备注)且零过程字段/表头裁切",
                    f"12 cols exact headers, height>=28, 0 forbidden tokens",
                    f"s1_cols={ws1.max_column}, h={s1_hdr_height}, hits={s1_forbidden_hits}",
                    not s1_forbidden_hits,
                )
                unlinked_s1 = sorted(set(s1_prop_codes) - s2_prop_codes)
                _add_assert(
                    assertions,
                    "QA-P4-16",
                    "Sheet 1 与 Sheet 2 通过唯一提案包编号 1:1 关联且零部件名称/组件名称全非空",
                    "non-empty S1, unlinked=[], comp_missing=[], md_p1_rows==len(S1)",
                    f"s1_cnt={len(s1_prop_codes)}, md_p1={md_p1_rows}, unlinked={unlinked_s1}, comp_missing={s1_comp_missing}",
                    bool(s1_prop_codes) and not unlinked_s1 and not s1_comp_missing and md_p1_rows == len(s1_prop_codes),
                )
                if has_estimated_bc_in_s1 and "YS_ESTIMATED_BC_INVESTMENT" not in manifest.get("yellow_signs_active", []):
                    s1_bc_remark_issues.append("missing_YS_ESTIMATED_BC_INVESTMENT_in_manifest")
                _add_assert(
                    assertions,
                    "QA-P4-17",
                    "人审汇总页备注列明确披露单车降本与B+C投入数据属性/来源(【正式报价】/【预估数据-待核价】/【零新增投入】)",
                    "0 remark/YS issues",
                    str(s1_bc_remark_issues),
                    not s1_bc_remark_issues,
                )

            # Yellow sign lineage check: all P1/P2c yellow signs must survive into final_manifest.json
            p2c = _load_json(os.path.join(run_dir, "P2", "p2c_value_matrix.json"))
            expected_ys = set(p1.get("yellow_signs", [])) | set(p2c.get("yellow_signs", []))
            actual_ys = set(manifest.get("yellow_signs_active", []))
            dropped_ys = sorted(expected_ys - actual_ys)
            _add_assert(assertions, "QA-P4-08", "上游全部诚实黄签无丢失传递至终版清单", "0 dropped", str(dropped_ys), not dropped_ys)

    p4_texts = [json.dumps(p4_full, ensure_ascii=False), json.dumps(p4_fmea, ensure_ascii=False)]
    if final_dir:
        manifest_p = os.path.join(run_dir, "P4", "final_manifest.json")
        if os.path.isfile(manifest_p):
            md_p = _load_json(manifest_p).get("deliverables", {}).get("md", "")
            if md_p and os.path.isfile(md_p):
                with open(md_p, "r", encoding="utf-8") as fp:
                    p4_texts.append(fp.read())
    p4_leaks = scan_contamination(run_dir, "P4", p4_texts, snapshot, p0.get("context", {}))
    _add_assert(assertions, "QA-P4-11", "P4 与终版交付防污染检查：零历史件号/示例术语/跨运行泄露", "0 leaks", str(p4_leaks), not p4_leaks)

    active_p4_ys = sorted(
        set(manifest.get("yellow_signs_active", []))
        | ({ys for fm in p4_fmea.get("fmea_rows", []) for ys in str(fm.get("yellow_sign", "")).split(",") if ys} if not manifest else set())
    )
    ok = all(a["status"] == "PASS" for a in assertions)
    return {
        "phase": "P4",
        "status": "PASS" if ok else "FAIL",
        "assertions": assertions,
        "blocking_errors": [a["rule"] for a in assertions if a["status"] != "PASS"],
        "warnings": list(p4_full.get("warnings", []) or []),
        "yellow_signs": active_p4_ys,
    }


def check_p5(run_dir: str) -> Dict[str, Any]:
    assertions: List[Dict[str, Any]] = []
    try:
        verify_upstream_gate_integrity(run_dir, "P4")
        _add_assert(assertions, "QA-P5-00", "前置 P4 门禁已签发 PASS 且制品 SHA-256 完整", "P4=PASS", "P4=PASS", True)
    except Exception as exc:
        _add_assert(assertions, "QA-P5-00", "前置 P4 门禁已签发 PASS 且制品 SHA-256 完整", "P4=PASS", str(exc), False)
        return {
            "phase": "P5",
            "status": "BLOCKED",
            "assertions": assertions,
            "blocking_errors": ["QA-P5-00"],
            "warnings": [],
            "yellow_signs": [],
        }

    p5_json_p = os.path.join(run_dir, "P5", "p5_roi_decision.json")
    p5_md_p = os.path.join(run_dir, "P5", "p5_roi_decision.md")
    if not (os.path.isfile(p5_json_p) and os.path.isfile(p5_md_p)):
        _add_assert(assertions, "QA-P5-01", "P5 产物 p5_roi_decision.(json|md) 齐全", "exist", "missing", False)
        return {
            "phase": "P5",
            "status": "FAIL",
            "assertions": assertions,
            "blocking_errors": ["QA-P5-01"],
            "warnings": [],
            "yellow_signs": [],
        }

    snapshot = _load_json(os.path.join(run_dir, "P0", "input_snapshot.json"))
    p0 = _load_json(os.path.join(run_dir, "P0", "p0_inspection.json"))
    p1 = _load_json(os.path.join(run_dir, "P1", "p1_cost_baseline.json"))
    p36 = _load_json(os.path.join(run_dir, "P3", "p3_6_convergence_pool.json"))
    p4_short = _load_json(os.path.join(run_dir, "P4", "p4_merged_shortlist.json"))
    p5 = _load_json(p5_json_p)

    cost_mode = str(p1.get("cost_mode", "COST_L3")).strip()
    ctx = p0.get("context", {})
    q_vol = float(ctx.get("annual_volume_q", 0.0) or 0.0)
    target_rate = float(ctx.get("target_saving_rate", 0.0) or 0.0)
    max_pb = float(ctx.get("max_payback_months", 0.0) or 0.0)

    aa = p5.get("account_a", {})
    bc = p5.get("account_bc", {})
    pb = p5.get("payback_months", {})
    pm = p5.get("portfolio_metrics", {})
    ys_act = set(p5.get("yellow_signs_active", []))
    net_sav = float(pm.get("portfolio_net_saving_pct", 0.0) or 0.0)
    lin_sav = float(pm.get("linear_sum_saving_pct", 0.0) or 0.0)
    inv_bc = float(bc.get("total_investment_bc_cny", 0.0) or 0.0)

    # QA-P5-01: Dual-Track ROI & anti-fabrication
    if cost_mode == "COST_L3":
        no_fab = (
            aa.get("baseline_unit_cost_cny") is None
            and aa.get("unit_saving_cny") is None
            and aa.get("annual_saving_a_cny") is None
            and aa.get("lifecycle_saving_a_cny") is None
            and aa.get("net_lifecycle_value_cny") is None
            and all(pb.get(k) is None for k in ("base_100pct", "conservative_85pct", "pessimistic_70pct", "sop_e3_stress_48pct", "bc_overrun_130pct"))
            and "YS_NO_ACTUAL_COST_CI_ONLY" in ys_act
        )
        denom = net_sav * q_vol * (max_pb / 12.0)
        exp_be = round(inv_bc / denom, 2) if denom > 1e-12 else None
        actual_be = p5.get("breakeven_baseline_price_cny")
        be_ok = (exp_be is None and actual_be is None) or (
            exp_be is not None and actual_be is not None and abs(float(actual_be) - exp_be) <= 0.05
        )
        _add_assert(
            assertions,
            "QA-P5-01",
            "Track B (COST_L3) 严禁编造CNY回收期/收益，保留YS_NO_ACTUAL_COST_CI_ONLY并准确计算P_breakeven",
            f"CNY fields=None, YS=present, P_breakeven={exp_be}",
            f"no_fab={no_fab}, actual_be={actual_be}",
            no_fab and be_ok,
        )
    else:
        base_cost = p1.get("total_anchor_cny") or p1.get("est_index_sum")
        exp_unit = round(float(base_cost) * net_sav, 4) if base_cost is not None else 0.0
        exp_ann = round(exp_unit * q_vol, 2)
        exp_pb_base = round(inv_bc / (exp_ann / 12.0), 2) if exp_ann > 0 else None
        exp_pb_pess = round(inv_bc / (exp_ann * 0.70 / 12.0), 2) if exp_ann > 0 else None
        exp_pb_over130 = round((inv_bc * 1.30) / (exp_ann / 12.0), 2) if exp_ann > 0 else None
        life_l = float(ctx.get("remaining_life_l", 0.0) or 0.0)
        max_lt = max([float(pr.get("lead_time_months") or 0.0) for pr in p5.get("proposals", []) if pr.get("included_in_portfolio")] or [0.0])
        exp_eff_life = round(max(0.0, life_l - max_lt / 12.0), 4)
        exp_life_sav = round(exp_ann * exp_eff_life, 2)
        pb_match = (
            aa.get("unit_saving_cny") is not None
            and abs(float(aa["unit_saving_cny"]) - exp_unit) <= 0.02
            and ((exp_pb_base is None and pb.get("base_100pct") is None) or abs(float(pb.get("base_100pct") or 0.0) - (exp_pb_base or 0.0)) <= 0.05)
            and ((exp_pb_pess is None and pb.get("pessimistic_70pct") is None) or abs(float(pb.get("pessimistic_70pct") or 0.0) - (exp_pb_pess or 0.0)) <= 0.05)
            and ((exp_pb_over130 is None and pb.get("bc_overrun_130pct") is None) or abs(float(pb.get("bc_overrun_130pct") or 0.0) - (exp_pb_over130 or 0.0)) <= 0.05)
            and abs(float(aa.get("lifecycle_saving_a_cny") or 0.0) - exp_life_sav) <= max(1.0, 0.005 * max(exp_life_sav, 1.0))
        )
        over_limit = (exp_pb_base is None) or (exp_pb_base > max_pb) or (exp_pb_pess is None) or (exp_pb_pess > max_pb)
        loop_ok = (not over_limit) or (p5.get("loop_03_triggered") is True and p5.get("decision") == "LOOP-03_TRIGGERED")
        _add_assert(
            assertions,
            "QA-P5-01",
            "Track A 三账(含扣除周期后有效寿命)、1.3xB+C超支压测与 1.0x/0.7x 触发 LOOP-03_TRIGGERED",
            f"unit={exp_unit}, pb_base={exp_pb_base}, pb_pess={exp_pb_pess}, eff_life={exp_eff_life}, over={over_limit}",
            f"pb_match={pb_match}, loop_ok={loop_ok}, decision={p5.get('decision')}",
            pb_match and loop_ok,
        )

    # QA-P5-02: MUTEX-* uniqueness, non-double-counting BC, P3 existence, multiplicative savings
    props = p5.get("proposals", [])
    primary_codes = {p["proposal_code"] for p in props if p.get("included_in_portfolio")}
    mutex_counts: Dict[str, int] = {}
    for p in props:
        mg = str(p.get("mutex_group", "") or "").strip()
        if mg and p.get("included_in_portfolio"):
            mutex_counts[mg] = mutex_counts.get(mg, 0) + 1
    bad_mutex = {k: v for k, v in mutex_counts.items() if v > 1}
    exp_bc = round(sum(float(p.get("total_bc_cny", 0.0)) for p in props if p.get("included_in_portfolio")), 2)
    bc_match = abs(exp_bc - inv_bc) <= 0.05

    ideas_by_id = {it["idea_id"]: it for it in p36.get("ideas", [])}
    missing_p3_ids = [
        r.get("idea_id")
        for r in p4_short.get("shortlisted", [])
        if r.get("idea_id") not in ideas_by_id
    ]
    primary_ideas = [
        ideas_by_id[r["idea_id"]]
        for r in p4_short.get("shortlisted", [])
        if r.get("proposal_code") in primary_codes and r.get("idea_id") in ideas_by_id
    ]
    exp_net, _, _ = qa_compute_multiplicative_savings(primary_ideas, p1, snapshot)
    mult_ok = (not missing_p3_ids) and (net_sav <= lin_sav + 1e-6) and abs(net_sav - exp_net) <= 1e-4
    _add_assert(
        assertions,
        "QA-P5-02",
        "MUTEX-* 互斥组唯一主推、无缺失P3源创意、B+C非重计与CALC分件乘法衰减严格<=线性和",
        f"0 multi-mutex, 0 missing_p3, inv_bc={exp_bc}, net={exp_net}",
        f"bad_mutex={bad_mutex}, missing_p3={missing_p3_ids}, inv_bc={inv_bc}, net={net_sav}",
        not bad_mutex and bc_match and mult_ok,
    )

    # QA-P5-03: TARGET_GAP_REPORT honesty when net_saving_pct < target_saving_rate
    has_gap = (net_sav + 1e-9) < target_rate
    tg = p5.get("target_gap_report", {})
    gap_md = os.path.join(run_dir, "P5", "target_gap_report.md")
    gap_ok = (tg.get("triggered") is has_gap) and ((not has_gap) or os.path.isfile(gap_md))
    _add_assert(
        assertions,
        "QA-P5-03",
        "未达标时诚实签发 TARGET_GAP_REPORT 并落盘 target_gap_report.md",
        f"gap_expected={has_gap}",
        f"triggered={tg.get('triggered')}, md_exists={os.path.isfile(gap_md)}",
        gap_ok,
    )

    # QA-P5-04: Fail-closed GATE-03 anti-self-sign & credential + CONDITIONAL_GO lock
    raw_host = p0.get("host_home_post")
    host_post = str(raw_host).strip().upper() if raw_host not in (None, "", "UNDECLARED") else "UNDECLARED"
    g3 = p5.get("gate_03", {})
    ind_rev = str(g3.get("independent_reviewer") or "").strip()
    ind_dept = str(g3.get("independent_reviewer_dept") or "").strip().upper()
    app_ref = str(g3.get("approval_ref") or "").strip()
    app_ts = str(g3.get("approval_timestamp") or "").strip()
    is_placeholder = (
        not ind_rev
        or ind_rev.upper().startswith("TODO")
        or bool(re.search(r"\b(AI|AGENT|BOT|ANTIGRAVITY)\b", ind_rev, re.I))
    )
    has_real_creds = (not is_placeholder) and bool(ind_dept) and ind_dept != "RD" and bool(app_ref) and bool(app_ts)
    if host_post in ("RD", "UNDECLARED") and not has_real_creds:
        g3_ok = (
            g3.get("status") == "HOLD_INDEPENDENT_SIGN_REQUIRED"
            and p5.get("decision") not in ("GO", "CONDITIONAL_GO")
        )
    else:
        g3_ok = str(g3.get("status", "")).startswith("PASS")

    blocking_assump_ys = {
        "YS_AI_PRELIMINARY_SCORE",
        "YS_ESTIMATED_BC_INVESTMENT",
        "YS_NO_TEST_TRUTH",
        "YS_NO_CAL_CLOSED",
        "YS_UNDECLARED_HOST_POST",
        "YS_NO_ACTUAL_COST_CI_ONLY",
        "YS_MIXED_QUOTE_PARTIAL_EST",
        "YS_FX_RATE_ASSUMED",
    }
    if p5.get("decision") == "GO" and (ys_act & blocking_assump_ys):
        g3_ok = False

    _add_assert(
        assertions,
        "QA-P5-04",
        "GATE-03 严格凭据校验(RD/未声明禁占位符自签) + 假设黄签禁签发无条件 GO",
        f"host={host_post}, real_creds={has_real_creds}",
        f"g3_status={g3.get('status')}, decision={p5.get('decision')}",
        g3_ok,
    )

    # QA-P5-05: Yellow signs & anti-contamination scan
    man_p = os.path.join(run_dir, "P4", "final_manifest.json")
    man_obj = _load_json(man_p) if os.path.isfile(man_p) else {}
    exp_ys = set(man_obj.get("yellow_signs_active", []))
    dropped_ys = sorted(exp_ys - ys_act)
    with open(p5_md_p, "r", encoding="utf-8") as fp:
        p5_md_txt = fp.read()
    p5_scan_obj = {k: v for k, v in p5.items() if k != "synced_final_deliverables"}
    leaks = scan_contamination(run_dir, "P5", [json.dumps(p5_scan_obj, ensure_ascii=False), p5_md_txt], snapshot, ctx)
    _add_assert(
        assertions,
        "QA-P5-05",
        "P5 黄签完整传承与防污染扫描(0历史件号/示例术语/跨运行泄露)",
        "0 dropped_ys, 0 leaks",
        f"dropped_ys={dropped_ys}, leaks={leaks}",
        not dropped_ys and not leaks,
    )

    # QA-P5-06: Authoritative final deliverables sync verification (no P4_PREVIEW_PENDING_P5)
    synced = p5.get("synced_final_deliverables") or {}
    sx_p = synced.get("xlsx") or synced.get("xlsx_path") or ""
    sm_p = synced.get("md") or synced.get("md_path") or ""
    sync_errs: List[str] = []
    if synced.get("p5_synced") is not True:
        sync_errs.append("p5_synced_not_true")
    if not sx_p or not os.path.isfile(sx_p):
        sync_errs.append("missing_synced_xlsx")
    if not sm_p or not os.path.isfile(sm_p):
        sync_errs.append("missing_synced_md")
    man_deliv = man_obj.get("deliverables") or {}
    if man_deliv.get("xlsx") and sx_p:
        if os.path.normcase(os.path.abspath(sx_p)) != os.path.normcase(os.path.abspath(man_deliv["xlsx"])):
            sync_errs.append("synced_path_mismatch_manifest(xlsx)")
    if man_deliv.get("md") and sm_p:
        if os.path.normcase(os.path.abspath(sm_p)) != os.path.normcase(os.path.abspath(man_deliv["md"])):
            sync_errs.append("synced_path_mismatch_manifest(md)")
    if not sync_errs:
        with open(sm_p, "r", encoding="utf-8") as fp_sm:
            sm_txt = fp_sm.read()
        if "P4_PREVIEW_PENDING_P5" in sm_txt or "待完成终版决策同步" in sm_txt:
            sync_errs.append("md_still_has_P4_PREVIEW_PENDING_P5")
        raw_dec = str(p5.get("decision", "") or "")
        dec_tokens = {
            "GO": ("建议通过", "GO"),
            "CONDITIONAL_GO": ("有条件通过", "CONDITIONAL_GO"),
            "HOLD_GATE_03": ("挂起", "HOLD_GATE_03"),
            "TARGET_GAP_REPORT": ("目标缺口", "未达标", "TARGET_GAP_REPORT"),
            "LOOP-03_TRIGGERED": ("回收期超限", "超期", "LOOP-03"),
        }.get(raw_dec, (raw_dec,))
        if raw_dec and not any(tok in sm_txt for tok in dec_tokens):
            sync_errs.append(f"md_missing_p5_decision({raw_dec})")
        wb_sy = openpyxl.load_workbook(sx_p, data_only=False)
        xlsx_scan_texts: List[str] = [sm_txt]
        for sn in wb_sy.sheetnames:
            ws_sy = wb_sy[sn]
            for row in ws_sy.iter_rows(min_row=1, max_row=ws_sy.max_row, max_col=ws_sy.max_column, values_only=True):
                for val in row:
                    if val is not None:
                        xlsx_scan_texts.append(str(val))
                        if "P4_PREVIEW_PENDING_P5" in str(val) or "待完成终版决策同步" in str(val):
                            sync_errs.append(f"{sn}_has_P4_PREVIEW_PENDING_P5")
        if SUMMARY_SHEET_NAME not in wb_sy.sheetnames or TRACE_SHEET_NAME not in wb_sy.sheetnames:
            sync_errs.append("synced_xlsx_missing_required_sheets")
        else:
            ws1_sy = wb_sy[SUMMARY_SHEET_NAME]
            s1_hdrs_sy = [str(ws1_sy.cell(6, c).value or "").strip() for c in range(1, 13)]
            if ws1_sy.max_column != 12 or s1_hdrs_sy != SUMMARY_EXPECTED_HEADERS:
                sync_errs.append("synced_s1_headers_mismatch")
            if abs(float(ws1_sy["K2"].value or 0.0) - net_sav) > 1e-4:
                sync_errs.append(f"synced_s1_net_saving_mismatch({ws1_sy['K2'].value}!={net_sav})")
            if abs(float(ws1_sy["B3"].value or 0.0) - inv_bc) > 0.05:
                sync_errs.append(f"synced_s1_inv_bc_mismatch({ws1_sy['B3'].value}!={inv_bc})")
            s1_rows_cnt = 0
            for rr in range(7, ws1_sy.max_row + 1):
                pc_v = str(ws1_sy.cell(rr, 1).value or "").strip()
                if pc_v:
                    s1_rows_cnt += 1
                    for cc in range(1, 13):
                        if cc == 11:
                            continue
                        cell_t = str(ws1_sy.cell(rr, cc).value or "")
                        if re.search(r"\b(?:REJECT|DROP|HOLD_BACKUP|BASELINE)\b", cell_t):
                            sync_errs.append(f"synced_s1_forbidden_token(R{rr}C{cc})")
            if s1_rows_cnt != len(primary_codes):
                sync_errs.append(f"synced_s1_row_count({s1_rows_cnt}!={len(primary_codes)})")
            ws2_sy = wb_sy[TRACE_SHEET_NAME]
            if ws2_sy.max_column != 29:
                sync_errs.append(f"synced_s2_cols({ws2_sy.max_column}!=29)")
        synced_leaks = scan_contamination(run_dir, "P5_SYNCED_FINAL", xlsx_scan_texts, snapshot, ctx)
        if synced_leaks:
            sync_errs.append(f"synced_final_contamination({synced_leaks})")
    _add_assert(
        assertions,
        "QA-P5-06",
        "P5 终裁回写 deliverables 全量独立重核(结构/数值一致性/零P4残留/防污染)",
        "0 sync errors",
        str(sync_errs),
        not sync_errs,
    )

    ok = all(a["status"] == "PASS" for a in assertions)
    return {
        "phase": "P5",
        "status": "PASS" if ok else "FAIL",
        "assertions": assertions,
        "blocking_errors": [a["rule"] for a in assertions if a["status"] != "PASS"],
        "warnings": [],
        "yellow_signs": sorted(ys_act),
    }


def write_gate_report(
    run_dir: str,
    phase: str,
    report: Dict[str, Any],
    verifier_mode: str = "CLI_TEST_HARNESS",
    baseline_lock_status: str = "UNKNOWN",
) -> None:
    out_dir = os.path.join(run_dir, phase)
    os.makedirs(out_dir, exist_ok=True)
    input_sha = ""
    snap_p = os.path.join(run_dir, "P0", "input_snapshot.json")
    if os.path.isfile(snap_p):
        try:
            input_sha = _load_json(snap_p).get("input_sha256", "")
        except Exception:
            input_sha = ""

    status_val = report["status"]
    blocking_errs = list(report["blocking_errors"])
    assertions = list(report["assertions"])
    if status_val == "PASS" and not str(input_sha or "").strip():
        status_val = "FAIL"
        blocking_errs.append("empty_input_sha256_on_PASS")
        assertions.append({
            "id": f"QA-{phase}-SHA",
            "rule": "PASS 门禁报告必须绑定非空 input_sha256",
            "expected": "non-empty sha256",
            "actual": repr(input_sha),
            "status": "FAIL",
        })

    art_hashes: Dict[str, str] = (
        collect_phase_artifact_hashes(run_dir, phase)
        if status_val == "PASS"
        else {}
    )
    up_input_hashes = collect_phase_input_hashes(run_dir, phase) if status_val == "PASS" else {}
    fin_deliv_hashes = collect_final_deliverable_hashes(run_dir, phase) if status_val == "PASS" and phase in ("P4", "P5") else {}

    full = {
        "run_id": os.path.basename(os.path.normpath(run_dir)),
        "phase": phase,
        "status": status_val,
        "checked_at": _now_iso(),
        "verifier_mode": verifier_mode,
        "baseline_lock_status": baseline_lock_status,
        "input_sha256": input_sha,
        "upstream_input_hashes": up_input_hashes,
        "final_deliverable_hashes": fin_deliv_hashes,
        "artifact_hashes": art_hashes,
        "assertions": assertions,
        "blocking_errors": blocking_errs,
        "warnings": report["warnings"],
        "yellow_signs": report["yellow_signs"],
    }
    report["status"] = status_val
    report["blocking_errors"] = blocking_errs
    report["assertions"] = assertions
    with open(os.path.join(out_dir, "gate_report.json"), "w", encoding="utf-8") as fp:
        json.dump(full, fp, ensure_ascii=False, indent=2)

    if full["status"] in ("FAIL", "BLOCKED") and os.path.isfile(os.path.join(run_dir, "pipeline_state.json")):
        try:
            orch_dir = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", "vave-proposal-maker", "scripts"))
            if orch_dir not in sys.path:
                sys.path.insert(0, orch_dir)
            from pipeline_state import record_gate as _sync_record_gate
            _sync_record_gate(run_dir, phase)
        except Exception as exc:
            print(f"WARN: failed to auto-sync pipeline_state on {phase} {full['status']}: {exc}", file=sys.stderr)


def main() -> int:
    parser = argparse.ArgumentParser(description="Independent VAVE QA Gatekeeper")
    parser.add_argument("--phase", required=True, choices=["P0", "P1", "P2", "P3", "P4", "P5", "ALL"])
    parser.add_argument("--run-dir", required=True)
    parser.add_argument("--final-dir", default=None)
    parser.add_argument(
        "--verifier-mode",
        default="CLI_TEST_HARNESS",
        choices=["INDEPENDENT_SUBAGENT", "CLI_TEST_HARNESS"],
        help="Execution origin: INDEPENDENT_SUBAGENT for isolated production QA runs, CLI_TEST_HARNESS for local regression tests",
    )
    args = parser.parse_args()

    lock_status, lock_errs = qa_verify_baseline_lock(REPO_ROOT)
    if lock_status == "LOCK_VIOLATION":
        print(f"[QA-BASELINE-LOCK] CRITICAL VIOLATION: {lock_errs}")
        return 2

    final_dir_resolved = args.final_dir
    if not final_dir_resolved:
        st_p = os.path.join(args.run_dir, "pipeline_state.json")
        if os.path.isfile(st_p):
            try:
                final_dir_resolved = _load_json(st_p).get("final_dir")
            except Exception:
                final_dir_resolved = None
        if not final_dir_resolved:
            man_p = os.path.join(args.run_dir, "P4", "final_manifest.json")
            if os.path.isfile(man_p):
                try:
                    deliv_x = (_load_json(man_p).get("deliverables") or {}).get("xlsx", "")
                    if deliv_x:
                        final_dir_resolved = os.path.dirname(deliv_x)
                except Exception:
                    final_dir_resolved = None

    if args.phase == "ALL":
        phases = ["P0", "P1", "P2", "P3", "P4"]
        if os.path.isfile(os.path.join(args.run_dir, "P5", "p5_roi_decision.json")):
            phases.append("P5")
    else:
        phases = [args.phase]

    overall_ok = True
    for ph in phases:
        if ph == "P0":
            rep = check_p0(args.run_dir)
        elif ph == "P1":
            rep = check_p1(args.run_dir)
        elif ph == "P2":
            rep = check_p2(args.run_dir)
        elif ph == "P3":
            rep = check_p3(args.run_dir)
        elif ph == "P4":
            rep = check_p4(args.run_dir, final_dir_resolved)
        elif ph == "P5":
            rep = check_p5(args.run_dir)
        else:
            raise ValueError(ph)

        write_gate_report(
            args.run_dir,
            ph,
            rep,
            verifier_mode=args.verifier_mode,
            baseline_lock_status=lock_status,
        )
        print(f"[QA-{ph}] status={rep['status']} ({len(rep['assertions'])} assertions)")
        if rep["status"] != "PASS":
            overall_ok = False
            for err in rep["blocking_errors"]:
                print(f"  -> BLOCK/FAIL: {err}")
            if args.phase == "ALL":
                break

    return 0 if overall_ok else 2


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
