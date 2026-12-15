# -*- coding: utf-8 -*-
"""
P5 双轨防编造三账 ROI 决策器：
- 前置校验 P4 gate_report.json == PASS 与制品完整性
- 按 PROP-xx 聚合入围提案，执行 MUTEX-* 互斥组唯一主推消歧（多余标为 HOLD_BACKUP 剔除账面）
- 对主推组合执行同件同源聚类去重 + 乘法衰减 1 - Π(1 - r_k)
- Track A (COST_L1 / COST_L1_MIXED / COST_L2): A/B/C 三账与 1.0×/0.85×/0.70× 三情景静态回收期 + 超期触发 LOOP-03
- Track B (COST_L3): 严格禁编造 CNY 回收期，保留 YS_NO_ACTUAL_COST_CI_ONLY，计算盈亏平衡总成单价门槛 P_breakeven
- 达不到 target_saving_rate 时诚实签发 TARGET_GAP_REPORT；RD 主持时强制校验 GATE-03 独立复核签字
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
from datetime import datetime, timezone
from typing import Any, Dict, List, Optional, Set, Tuple

QA_SCRIPT_DIR = os.path.abspath(
    os.path.join(os.path.dirname(__file__), "..", "..", "vave-qa-gatekeeper", "scripts")
)
P4_SCRIPT_DIR = os.path.abspath(
    os.path.join(os.path.dirname(__file__), "..", "..", "vave-p4-eval-fmea", "scripts")
)
if QA_SCRIPT_DIR not in sys.path:
    sys.path.insert(0, QA_SCRIPT_DIR)
from contamination_guard import verify_run_path_isolation, verify_upstream_gate_integrity

DEFAULT_FX_USD_CNY = 6.7695
TRACK_A_MODES = {"COST_L1", "COST_L1_MIXED", "COST_L2"}
ALLOWED_BC_GRADES = {"QUOTED_VENDOR", "ESTIMATED_ENGINEERING", "ZERO_INVESTMENT"}
BC_QUOTE_SOURCE_RE = re.compile(r"^(QUOTE|INPUT|CONTRACT|RESEARCH):.+")


def _now_iso() -> str:
    return datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")


def _cluster_key(idea: Dict[str, Any]) -> str:
    explicit_grp = str(idea.get("mutex_group", "") or "").strip()
    if explicit_grp:
        return explicit_grp.upper()
    raw = str(idea.get("overlap_cluster_id", "") or "").strip()
    if raw in ("", "STANDALONE", "-", "—"):
        return str(idea.get("idea_id", "")).strip()
    up = raw.upper()
    parts = up.split("-")
    if up.startswith("MUTEX-") and len(parts) >= 3:
        return "-".join(parts[:2])
    return raw


def _compute_subtree_lines(
    tp: str,
    p1: Dict[str, Any],
    snapshot: Dict[str, Any],
) -> List[Dict[str, Any]]:
    """定位某 target_part_no 在 P1 lines 中对应的不重复物理行/子组件行集合。"""
    p1_lines = p1.get("lines", [])
    by_no = {x["part_no"]: x for x in p1_lines}
    if tp in by_no:
        return [by_no[tp]]
    if tp == p1.get("assembly_part_no"):
        return list(p1_lines)

    children_map: Dict[str, List[str]] = {}
    for r in snapshot.get("bom_rows", []):
        pp = str(r.get("parent_part_no", "") or "").strip()
        pn = str(r.get("part_no", "") or "").strip()
        if pp and pn:
            children_map.setdefault(pp, []).append(pn)

    desc: Set[str] = set()
    stack = [tp]
    while stack:
        cur = stack.pop()
        if cur in desc:
            continue
        desc.add(cur)
        desc.add(f"PROC-{cur}")
        for ch in children_map.get(cur, []):
            stack.append(ch)

    return [ln for ln in p1_lines if ln["part_no"] in desc or ln.get("l2_sub_id") == tp]


_PART_DERIV_RE = re.compile(
    r"\b(CI|MAT_CI|PROC_CI|FINISH_CI|BOP_CI|MAT_RATIO|PROC_RATIO|FINISH_RATIO)\s*\(\s*([^()\"'=]+?)(?:=[^()]*)?\s*\)"
)


def _allocate_saving_by_part(
    idea: Dict[str, Any],
    sub_lines: Dict[str, float],
    p1: Dict[str, Any],
    snapshot: Dict[str, Any],
) -> Dict[str, float]:
    """根据 P3 saving_derivation CALC 算式精确分配同一创意在多个目标零件上的降幅权重，避免均值平摊。"""
    sav = float(idea.get("estimated_saving_pct", 0.0) or 0.0)
    cap_ci = sum(sub_lines.values())
    if cap_ci <= 1e-12 or not sub_lines:
        return {}
    if len(sub_lines) == 1:
        only_p = next(iter(sub_lines))
        return {only_p: min(1.0, sav / cap_ci)}

    deriv = str(idea.get("saving_derivation", "") or "").strip()
    tokens = [m.group(2).strip() for m in _PART_DERIV_RE.finditer(deriv)]
    if len(set(tokens)) >= 2:
        part_weights: Dict[str, float] = {}
        # Match coefficient preceding each function token if additive, else weight by referenced token sub_lines ci
        p1_by_no = {x["part_no"]: x for x in p1.get("lines", [])}
        for m in _PART_DERIV_RE.finditer(deriv):
            tok = m.group(2).strip()
            tok_lines = _compute_subtree_lines(tok, p1, snapshot)
            if not tok_lines:
                continue
            prefix = deriv[: m.start()]
            coef_m = re.search(r"(\d+(?:\.\d+)?)\s*\*\s*$", prefix)
            coef = float(coef_m.group(1)) if coef_m else 1.0
            for ln in tok_lines:
                pno = ln["part_no"]
                if pno in sub_lines:
                    part_weights[pno] = part_weights.get(pno, 0.0) + coef * float(ln["ci_share"])
        w_sum = sum(part_weights.values())
        if w_sum > 1e-12:
            res: Dict[str, float] = {}
            for pno, ci_v in sub_lines.items():
                if ci_v <= 1e-12:
                    continue
                share = (part_weights.get(pno, 0.0) / w_sum) * sav
                if share > 0:
                    res[pno] = min(1.0, share / ci_v)
            if res:
                return res

    uniform_ratio = min(1.0, sav / cap_ci)
    return {pno: uniform_ratio for pno in sub_lines}


def compute_multiplicative_savings(
    ideas: List[Dict[str, Any]],
    p1: Dict[str, Any],
    snapshot: Dict[str, Any],
) -> Tuple[float, float, List[Dict[str, Any]]]:
    """
    对传入创意集合执行同件同源聚类去重 + 乘法衰减 1 - Π(1 - r_k)。
    返回 (net_saving_pct, linear_sum_saving_pct, part_breakdown)。
    """
    p1_by_no = {x["part_no"]: x for x in p1.get("lines", [])}
    part_clusters: Dict[str, Dict[str, float]] = {}
    raw_linear = 0.0

    for it in ideas:
        sav = float(it.get("estimated_saving_pct", 0.0) or 0.0)
        if sav <= 0:
            continue
        if it.get("stage1_redline_test_fixture") or str(it.get("overlap_cluster_id", "")).upper().startswith("REJECT-TEST"):
            continue
        raw_linear += sav
        t_parts = list(it.get("target_part_nos", []))
        sub_lines: Dict[str, float] = {}
        for tp in t_parts:
            for ln in _compute_subtree_lines(tp, p1, snapshot):
                sub_lines[ln["part_no"]] = float(ln["ci_share"])
        per_part_ratios = _allocate_saving_by_part(it, sub_lines, p1, snapshot)
        if not per_part_ratios:
            continue
        ckey = _cluster_key(it)
        for pno, ratio in per_part_ratios.items():
            c_map = part_clusters.setdefault(pno, {})
            c_map[ckey] = max(c_map.get(ckey, 0.0), ratio)

    breakdown: List[Dict[str, Any]] = []
    net_total = 0.0
    for pno, c_map in part_clusters.items():
        if not c_map:
            continue
        rates = list(c_map.values())
        remain = 1.0
        for r in rates:
            remain *= (1.0 - min(1.0, max(0.0, r)))
        net_part = 1.0 - remain
        ci_p = float(p1_by_no[pno]["ci_share"]) if pno in p1_by_no else 0.0
        net_assy = net_part * ci_p
        net_total += net_assy
        breakdown.append({
            "part_no": pno,
            "part_name": p1_by_no[pno]["part_name"] if pno in p1_by_no else pno,
            "ci_part": round(ci_p, 8),
            "cluster_count": len(rates),
            "clusters": {k: round(v, 6) for k, v in c_map.items()},
            "linear_part_saving_pct": round(sum(rates), 6),
            "net_part_saving_pct": round(net_part, 6),
            "net_assembly_saving_pct": round(net_assy, 6),
        })

    breakdown.sort(key=lambda x: x["net_assembly_saving_pct"], reverse=True)
    return round(net_total, 6), round(raw_linear, 6), breakdown


def _to_cny(val: Any, currency: str, fx_usd_cny: float) -> float:
    num = float(val or 0.0)
    curr = str(currency or "CNY").strip().upper()
    if curr == "CNY" or abs(num) < 1e-12:
        return round(num, 2)
    if curr == "USD":
        return round(num * fx_usd_cny, 2)
    raise ValueError(f"UNSUPPORTED_FX_CONVERSION: P5 暂未配置外币 {curr} 对 CNY 的锁定汇率")


def _extract_idea_bc_cny(idea: Dict[str, Any], fx_usd_cny: float) -> Tuple[float, float]:
    curr = str(idea.get("currency", "CNY") or "CNY").strip().upper()
    if "tooling_b_cny" in idea and idea["tooling_b_cny"] is not None:
        b = _to_cny(idea["tooling_b_cny"], curr, fx_usd_cny)
    elif "tooling_b_usd" in idea and idea["tooling_b_usd"] is not None:
        b = _to_cny(idea["tooling_b_usd"], "USD", fx_usd_cny)
    else:
        b = 0.0

    if "validation_c_cny" in idea and idea["validation_c_cny"] is not None:
        c = _to_cny(idea["validation_c_cny"], curr, fx_usd_cny)
    elif "validation_c_usd" in idea and idea["validation_c_usd"] is not None:
        c = _to_cny(idea["validation_c_usd"], "USD", fx_usd_cny)
    else:
        c = 0.0
    return max(0.0, b), max(0.0, c)


def _extract_mutex_group(
    pcode: str,
    p4_rows: List[Dict[str, Any]],
    p3_ideas: List[Dict[str, Any]],
    prop_override: Dict[str, Any],
) -> str:
    if prop_override.get("mutex_group"):
        mg = str(prop_override["mutex_group"]).strip()
        if mg not in ("", "-", "—"):
            return mg
    for r in p4_rows:
        mg = str(r.get("mutex_group", "") or "").strip()
        if mg not in ("", "-", "—"):
            return mg
    for it in p3_ideas:
        oc = str(it.get("overlap_cluster_id", "") or "").strip()
        if oc.upper().startswith("MUTEX-"):
            return oc
    return ""


def _resolve_proposal_portfolio(
    shortlisted: List[Dict[str, Any]],
    ideas_by_id: Dict[str, Dict[str, Any]],
    p1: Dict[str, Any],
    snapshot: Dict[str, Any],
    p5_inp: Dict[str, Any],
    fx_usd_cny: float,
) -> Tuple[List[Dict[str, Any]], Dict[str, Dict[str, Any]], List[Dict[str, Any]]]:
    """
    按 PROP-xx 聚合入围创意，解析 MUTEX-* 互斥组（每组至多 1 个 PRIMARY_SELECTED，其余 HOLD_BACKUP）。
    返回 (proposals_summary, mutex_resolutions, primary_ideas)。
    """
    grouped: Dict[str, List[Dict[str, Any]]] = {}
    for row in shortlisted:
        pcode = str(row.get("proposal_code") or "PROP-UNASSIGNED").strip()
        grouped.setdefault(pcode, []).append(row)

    prop_overrides = p5_inp.get("proposals", {}) if isinstance(p5_inp.get("proposals"), dict) else {}
    mutex_overrides = (
        p5_inp.get("mutex_primary_override", {})
        if isinstance(p5_inp.get("mutex_primary_override"), dict)
        else {}
    )

    prelim_props: List[Dict[str, Any]] = []
    for pcode in sorted(grouped.keys()):
        p4_rows = grouped[pcode]
        p3_ideas: List[Dict[str, Any]] = []
        for r in p4_rows:
            iid = str(r.get("idea_id", "")).strip()
            if iid not in ideas_by_id:
                raise ValueError(f"P5_MISSING_P3_IDEA: 入围创意 {iid} 在 P3 收敛池中不存在，严禁以P4局部副本伪造P3源数据")
            base_idea = dict(ideas_by_id[iid])
            p3_ideas.append(base_idea)

        ov = prop_overrides.get(pcode, {}) if isinstance(prop_overrides.get(pcode), dict) else {}
        mgroup = _extract_mutex_group(pcode, p4_rows, p3_ideas, ov)

        prop_net_sav, prop_lin_sav, _ = compute_multiplicative_savings(p3_ideas, p1, snapshot)

        # Order-independent B/C cluster deduplication: always keep max(B), max(C) and conservative grade
        cluster_bc: Dict[str, Tuple[float, float, str, List[str]]] = {}
        for it in p3_ideas:
            ck = _cluster_key(it)
            b_v, c_v = _extract_idea_bc_cny(it, fx_usd_cny)
            raw_g = str(it.get("bc_cost_grade", "") or "").strip().upper()
            if not raw_g:
                raw_g = "ESTIMATED_ENGINEERING" if (b_v + c_v) > 0 else "ZERO_INVESTMENT"
            raw_s = str(it.get("bc_cost_source", "") or "").strip()
            if not raw_s:
                raw_s = "工程类比预估（尚未取得供应商/试验室正式报价）" if (b_v + c_v) > 0 else "无新增模具及台架试验投资"
            prev = cluster_bc.get(ck)
            if prev is None:
                cluster_bc[ck] = (b_v, c_v, raw_g, [raw_s])
            else:
                new_b = max(prev[0], b_v)
                new_c = max(prev[1], c_v)
                grades = {prev[2], raw_g}
                if (new_b + new_c) <= 0.0:
                    merged_g = "ZERO_INVESTMENT"
                elif grades == {"QUOTED_VENDOR"}:
                    merged_g = "QUOTED_VENDOR"
                else:
                    merged_g = "ESTIMATED_ENGINEERING"
                merged_srcs = list(dict.fromkeys([*prev[3], raw_s]))
                cluster_bc[ck] = (new_b, new_c, merged_g, merged_srcs)

        b_sum = sum(v[0] for v in cluster_bc.values())
        c_sum = sum(v[1] for v in cluster_bc.values())
        if "tooling_b_cny" in ov and ov["tooling_b_cny"] is not None:
            new_b_ov = _to_cny(ov["tooling_b_cny"], ov.get("currency", "CNY"), fx_usd_cny)
            if b_sum > 0.0 and new_b_ov <= 0.0:
                raise ValueError(f"P5_BC_ZERO_OVERRIDE_BLOCKED: {pcode} 上游P3已有 B={b_sum:.2f} CNY，严禁在P5输入中静默清零")
            b_sum = new_b_ov
        if "validation_c_cny" in ov and ov["validation_c_cny"] is not None:
            new_c_ov = _to_cny(ov["validation_c_cny"], ov.get("currency", "CNY"), fx_usd_cny)
            if c_sum > 0.0 and new_c_ov <= 0.0:
                raise ValueError(f"P5_BC_ZERO_OVERRIDE_BLOCKED: {pcode} 上游P3已有 C={c_sum:.2f} CNY，严禁在P5输入中静默清零")
            c_sum = new_c_ov

        pos_entries = [(v[2], src) for v in cluster_bc.values() if (v[0] + v[1]) > 0 for src in v[3]]
        if (b_sum + c_sum) <= 0.0:
            prop_bc_grade = "ZERO_INVESTMENT"
            prop_bc_sources = [ov.get("bc_cost_source") or "无新增模具及台架试验投资"]
        elif ov.get("bc_cost_grade"):
            prop_bc_grade = str(ov["bc_cost_grade"]).strip().upper()
            if prop_bc_grade not in ALLOWED_BC_GRADES:
                raise ValueError(f"BC_PROVENANCE_ERROR: {pcode}.bc_cost_grade={prop_bc_grade!r} 非法")
            ov_src = str(ov.get("bc_cost_source", "") or "").strip()
            if prop_bc_grade == "QUOTED_VENDOR" and not BC_QUOTE_SOURCE_RE.match(ov_src):
                raise ValueError(f"BC_PROVENANCE_ERROR: {pcode} 声明 QUOTED_VENDOR 缺少合法 QUOTE:/INPUT:/CONTRACT:/RESEARCH: 依据")
            prop_bc_sources = [ov_src or "工程类比预估（尚未取得供应商/试验室正式报价）"]
        else:
            if pos_entries and all(g == "QUOTED_VENDOR" for g, _ in pos_entries):
                prop_bc_grade = "QUOTED_VENDOR"
            else:
                prop_bc_grade = "ESTIMATED_ENGINEERING"
            prop_bc_sources = list(dict.fromkeys(s for _, s in pos_entries if s)) or [
                "工程类比预估（尚未取得供应商/试验室正式报价）"
            ]

        joined_bc_src = "; ".join(prop_bc_sources)
        if prop_bc_grade == "QUOTED_VENDOR":
            bc_prov_label = f"【供应商/试验室正式报价】{joined_bc_src}"
        elif prop_bc_grade == "ZERO_INVESTMENT":
            bc_prov_label = f"【零新增投入】{joined_bc_src}"
        else:
            bc_prov_label = f"【预估数据-待核价】{joined_bc_src}（立项前须由供应商/试验室正式报价确认）"

        yes_scores = [
            float(r.get("weighted_score", 0.0))
            for r in p4_rows
            if str(r.get("final_decision", "")).strip().upper().startswith("YES")
        ]
        all_scores = [float(r.get("weighted_score", 0.0)) for r in p4_rows]
        primary_score = max(yes_scores) if yes_scores else (max(all_scores) if all_scores else 0.0)
        avg_score = round(sum(all_scores) / len(all_scores), 4) if all_scores else 0.0

        lead_months = max(
            [float(it.get("lead_time_months", 0.0) or 0.0) for it in p3_ideas]
            + [float(ov.get("lead_time_months", 0.0) or 0.0)]
        )
        offsetting_risks = [
            str(it.get("offsetting_cost_risk") or r.get("offsetting_cost_risk") or "").strip()
            for r, it in zip(p4_rows, p3_ideas)
            if str(it.get("offsetting_cost_risk") or r.get("offsetting_cost_risk") or "").strip()
            and str(it.get("offsetting_cost_risk") or r.get("offsetting_cost_risk") or "").strip() not in ("-", "—")
        ]
        if ov.get("offsetting_cost_risk"):
            offsetting_risks.append(str(ov["offsetting_cost_risk"]).strip())

        prelim_props.append({
            "proposal_code": pcode,
            "idea_ids": [str(r.get("idea_id", "")) for r in p4_rows],
            "idea_count": len(p4_rows),
            "mutex_group": mgroup,
            "primary_score": round(primary_score, 4),
            "avg_weighted_score": avg_score,
            "proposal_linear_saving_pct": prop_lin_sav,
            "proposal_net_saving_pct": prop_net_sav,
            "tooling_b_cny": round(b_sum, 2),
            "validation_c_cny": round(c_sum, 2),
            "total_bc_cny": round(b_sum + c_sum, 2),
            "bc_cost_grade": prop_bc_grade,
            "bc_cost_sources": prop_bc_sources,
            "bc_provenance_label": bc_prov_label,
            "lead_time_months": round(lead_months, 1) if lead_months > 0 else None,
            "offsetting_cost_risks": list(dict.fromkeys(offsetting_risks)),
            "selection_status": "PRIMARY_SELECTED",
            "included_in_portfolio": True,
            "_ideas": p3_ideas,
        })

    # R2-04: Cleanup singleton MUTEX-* groups (<=1 surviving proposal has no mutual exclusion)
    mg_counts: Dict[str, int] = {}
    for pr in prelim_props:
        mg = pr["mutex_group"]
        if mg:
            mg_counts[mg] = mg_counts.get(mg, 0) + 1
    for pr in prelim_props:
        if pr["mutex_group"] and mg_counts.get(pr["mutex_group"], 0) <= 1:
            pr["mutex_group"] = ""

    # Resolve MUTEX-* groups: at most 1 PRIMARY_SELECTED per group
    mutex_groups: Dict[str, List[Dict[str, Any]]] = {}
    for pr in prelim_props:
        mg = pr["mutex_group"]
        if mg:
            mutex_groups.setdefault(mg, []).append(pr)

    for ov_mg in mutex_overrides:
        if ov_mg not in mutex_groups:
            raise ValueError(
                f"INVALID_MUTEX_OVERRIDE: mutex_primary_override 引用了不存在或已退化互斥组 {ov_mg!r}"
            )

    mutex_resolutions: Dict[str, Dict[str, Any]] = {}
    for mg, members in sorted(mutex_groups.items()):
        forced = str(mutex_overrides.get(mg, "") or "").strip()
        member_codes = {m["proposal_code"] for m in members}
        if forced:
            if forced not in member_codes:
                raise ValueError(
                    f"INVALID_MUTEX_OVERRIDE: 互斥组 {mg} 指定主推 {forced!r} 不在候选成员 {sorted(member_codes)} 中"
                )
            winner_code = forced
            rule_used = "USER_EXPLICIT_OVERRIDE"
        else:
            winner = sorted(
                members,
                key=lambda m: (-m["primary_score"], -m["proposal_net_saving_pct"], m["proposal_code"]),
            )[0]
            winner_code = winner["proposal_code"]
            rule_used = "HIGHEST_WEIGHTED_SCORE_THEN_SAVING"

        hold_codes: List[str] = []
        for m in members:
            if m["proposal_code"] == winner_code:
                m["selection_status"] = "PRIMARY_SELECTED"
                m["included_in_portfolio"] = True
            else:
                m["selection_status"] = "HOLD_BACKUP"
                m["included_in_portfolio"] = False
                hold_codes.append(m["proposal_code"])

        mutex_resolutions[mg] = {
            "mutex_group": mg,
            "candidates": [m["proposal_code"] for m in members],
            "primary_selected": winner_code,
            "hold_backups": hold_codes,
            "resolution_rule": rule_used,
        }

    primary_ideas: List[Dict[str, Any]] = []
    for pr in prelim_props:
        if pr["included_in_portfolio"]:
            primary_ideas.extend(pr["_ideas"])
        del pr["_ideas"]

    return prelim_props, mutex_resolutions, primary_ideas


def _compute_payback(inv_bc: float, annual_saving: Optional[float], factor: float) -> Optional[float]:
    if annual_saving is None or annual_saving <= 0 or factor <= 0:
        return None
    eff_annual = annual_saving * factor
    if eff_annual <= 0:
        return None
    return round(inv_bc / (eff_annual / 12.0), 2)


def run_p5(
    run_dir: str,
    p5_input_path: Optional[str] = None,
    fx_usd_cny: float = DEFAULT_FX_USD_CNY,
) -> Dict[str, Any]:
    verify_upstream_gate_integrity(run_dir, "P4")
    p5_inp: Dict[str, Any] = {}
    if p5_input_path:
        verify_run_path_isolation(run_dir, p5_input_path, "p5_input")
        with open(p5_input_path, "r", encoding="utf-8") as fp:
            p5_inp = json.load(fp)
    if p5_inp.get("fx_usd_cny"):
        fx_usd_cny = float(p5_inp["fx_usd_cny"])

    with open(os.path.join(run_dir, "P0", "input_snapshot.json"), "r", encoding="utf-8") as fp:
        snapshot = json.load(fp)
    with open(os.path.join(run_dir, "P0", "p0_inspection.json"), "r", encoding="utf-8") as fp:
        p0 = json.load(fp)
    with open(os.path.join(run_dir, "P1", "p1_cost_baseline.json"), "r", encoding="utf-8") as fp:
        p1 = json.load(fp)
    with open(os.path.join(run_dir, "P3", "p3_6_convergence_pool.json"), "r", encoding="utf-8") as fp:
        p36 = json.load(fp)
    with open(os.path.join(run_dir, "P4", "p4_merged_shortlist.json"), "r", encoding="utf-8") as fp:
        p4_short = json.load(fp)
    manifest_p = os.path.join(run_dir, "P4", "final_manifest.json")
    p4_manifest = {}
    if os.path.isfile(manifest_p):
        with open(manifest_p, "r", encoding="utf-8") as fp:
            p4_manifest = json.load(fp)

    shortlisted = p4_short.get("shortlisted", [])
    ideas_by_id = {it["idea_id"]: it for it in p36.get("ideas", [])}
    proposals, mutex_resolutions, primary_ideas = _resolve_proposal_portfolio(
        shortlisted=shortlisted,
        ideas_by_id=ideas_by_id,
        p1=p1,
        snapshot=snapshot,
        p5_inp=p5_inp,
        fx_usd_cny=fx_usd_cny,
    )

    net_saving_pct, linear_sum_pct, part_breakdown = compute_multiplicative_savings(
        primary_ideas, p1, snapshot
    )

    primary_props = [p for p in proposals if p["included_in_portfolio"]]
    backup_props = [p for p in proposals if not p["included_in_portfolio"]]

    tooling_b_cny = round(sum(p["tooling_b_cny"] for p in primary_props), 2)
    validation_c_cny = round(sum(p["validation_c_cny"] for p in primary_props), 2)
    total_investment_bc_cny = round(tooling_b_cny + validation_c_cny, 2)
    backup_investment_excluded_cny = round(sum(p["total_bc_cny"] for p in backup_props), 2)

    ctx = p0.get("context", {})
    q_vol = float(ctx.get("annual_volume_q", 0.0) or 0.0)
    life_l = float(ctx.get("remaining_life_l", 0.0) or 0.0)
    target_rate = float(ctx.get("target_saving_rate", 0.0) or 0.0)
    max_payback = float(ctx.get("max_payback_months", 0.0) or 0.0)
    cost_mode = str(p1.get("cost_mode", "COST_L3")).strip()

    baseline_ys = sorted(
        set(p4_manifest.get("yellow_signs_active", []))
        | set(p0.get("yellow_signs", []))
        | set(p1.get("yellow_signs", []))
        | {ys for r in shortlisted for ys in r.get("merged_yellow_signs", [])}
    )

    pos_primary_grades = {p.get("bc_cost_grade", "ESTIMATED_ENGINEERING") for p in primary_props if p.get("total_bc_cny", 0.0) > 0}
    if not pos_primary_grades:
        bc_grade_summary = "ZERO_INVESTMENT"
    elif pos_primary_grades == {"QUOTED_VENDOR"}:
        bc_grade_summary = "QUOTED_VENDOR"
    elif "QUOTED_VENDOR" in pos_primary_grades:
        bc_grade_summary = "MIXED_QUOTED_ESTIMATED"
    else:
        bc_grade_summary = "ESTIMATED_ENGINEERING"
    if bc_grade_summary in ("ESTIMATED_ENGINEERING", "MIXED_QUOTED_ESTIMATED") and "YS_ESTIMATED_BC_INVESTMENT" not in baseline_ys:
        baseline_ys.append("YS_ESTIMATED_BC_INVESTMENT")

    max_primary_lt = max([float(p.get("lead_time_months") or 0.0) for p in primary_props] or [0.0])
    effective_life_years = round(max(0.0, life_l - max_primary_lt / 12.0), 4)

    if cost_mode in TRACK_A_MODES:
        roi_track = "TRACK_A_CNY_ANCHORED"
        base_cost = p1.get("total_anchor_cny")
        if base_cost is None:
            base_cost = p1.get("est_index_sum")
        baseline_unit_cost_cny = round(float(base_cost), 4) if base_cost is not None else None
        unit_saving_cny = (
            round(baseline_unit_cost_cny * net_saving_pct, 4)
            if baseline_unit_cost_cny is not None
            else None
        )
        annual_saving_a_cny = (
            round(unit_saving_cny * q_vol, 2)
            if unit_saving_cny is not None
            else None
        )
        lifecycle_saving_a_gross_cny = (
            round(annual_saving_a_cny * life_l, 2)
            if annual_saving_a_cny is not None
            else None
        )
        lifecycle_saving_a_cny = (
            round(annual_saving_a_cny * effective_life_years, 2)
            if annual_saving_a_cny is not None
            else None
        )
        net_lifecycle_value_cny = (
            round(lifecycle_saving_a_cny - total_investment_bc_cny, 2)
            if lifecycle_saving_a_cny is not None
            else None
        )
        payback_months = {
            "base_100pct": _compute_payback(total_investment_bc_cny, annual_saving_a_cny, 1.00),
            "conservative_85pct": _compute_payback(total_investment_bc_cny, annual_saving_a_cny, 0.85),
            "pessimistic_70pct": _compute_payback(total_investment_bc_cny, annual_saving_a_cny, 0.70),
            "sop_e3_stress_48pct": _compute_payback(total_investment_bc_cny, annual_saving_a_cny, 0.48),
            "bc_overrun_130pct": _compute_payback(total_investment_bc_cny * 1.30, annual_saving_a_cny, 1.00),
        }
        breakeven_baseline_price_cny = None
        pb_base = payback_months["base_100pct"]
        pb_pess = payback_months["pessimistic_70pct"]
        loop_03_triggered = (
            (pb_base is None)
            or (pb_base > max_payback)
            or (pb_pess is None)
            or (pb_pess > max_payback)
        )
        loop_03_reason = (
            f"静态回收期超限：基准(1.0x)={pb_base}月 / 悲观(0.70x)={pb_pess}月 > 上限 {max_payback} 月"
            f"（B+C={total_investment_bc_cny:.2f} CNY, 年化A={annual_saving_a_cny} CNY），须按 LOOP-03 退回 P4 优化高投入提案包"
            if loop_03_triggered
            else None
        )
        pessimistic_payback_warning = False
    else:
        # Track B: COST_L3 — strictly NO fabricated CNY savings or payback months!
        roi_track = "TRACK_B_COST_L3_NO_CNY_FABRICATION"
        baseline_unit_cost_cny = None
        unit_saving_cny = None
        annual_saving_a_cny = None
        lifecycle_saving_a_gross_cny = None
        lifecycle_saving_a_cny = None
        net_lifecycle_value_cny = None
        payback_months = {
            "base_100pct": None,
            "conservative_85pct": None,
            "pessimistic_70pct": None,
            "sop_e3_stress_48pct": None,
            "bc_overrun_130pct": None,
        }
        denom = net_saving_pct * q_vol * (max_payback / 12.0)
        breakeven_baseline_price_cny = round(total_investment_bc_cny / denom, 2) if denom > 1e-12 else None
        loop_03_triggered = False
        loop_03_reason = None
        pessimistic_payback_warning = False
        if "YS_NO_ACTUAL_COST_CI_ONLY" not in baseline_ys:
            baseline_ys.append("YS_NO_ACTUAL_COST_CI_ONLY")

    # Standalone proposal ROI / payback ranking
    for pr in proposals:
        p_sav = float(pr.get("proposal_net_saving_pct", 0.0) or 0.0)
        p_bc = float(pr.get("total_bc_cny", 0.0) or 0.0)
        if cost_mode in TRACK_A_MODES and baseline_unit_cost_cny is not None:
            p_ann = round(float(baseline_unit_cost_cny) * p_sav * q_vol, 2)
            pr["standalone_annual_saving_cny"] = p_ann
            pr["standalone_payback_months"] = _compute_payback(p_bc, p_ann, 1.00)
            pr["standalone_breakeven_price_cny"] = None
            pr["_roi_sort_key"] = (
                pr["standalone_payback_months"] if pr["standalone_payback_months"] is not None else 1e9,
                -p_ann,
                pr["proposal_code"],
            )
        else:
            p_den = p_sav * q_vol * (max_payback / 12.0)
            p_be = round(p_bc / p_den, 2) if p_den > 1e-12 else None
            pr["standalone_annual_saving_cny"] = None
            pr["standalone_payback_months"] = None
            pr["standalone_breakeven_price_cny"] = p_be
            pr["_roi_sort_key"] = (
                p_be if p_be is not None else 1e9,
                -p_sav,
                pr["proposal_code"],
            )
    for rank_i, pr_sorted in enumerate(sorted(proposals, key=lambda x: x["_roi_sort_key"]), start=1):
        pr_sorted["roi_rank"] = rank_i
    for pr in proposals:
        pr.pop("_roi_sort_key", None)

    # Target Gap Report check (honest gap, zero padding)
    gap_pct = round(max(0.0, target_rate - net_saving_pct), 6)
    target_gap_triggered = (net_saving_pct + 1e-9) < target_rate
    target_gap_report = {
        "triggered": target_gap_triggered,
        "target_saving_rate": round(target_rate, 6),
        "achieved_net_saving_pct": net_saving_pct,
        "gap_pct": gap_pct,
        "hold_backup_proposals": [p["proposal_code"] for p in backup_props],
        "recommended_external_permissions": (
            [
                "向 PM/整车架构申请局部非安全非冻结装配边界放宽，解锁 L1/L2 架构整合潜力",
                "核实是否有跨平台合并年量 Q 摊薄 B+C 投入的商务窗口",
                f"如当前边界不可松动，建议管理层正式批复将目标由 {target_rate*100:.2f}% 调整为可达成 {net_saving_pct*100:.2f}%（严禁数字凑数）",
            ]
            if target_gap_triggered
            else []
        ),
    }

    # GATE-03 fail-closed anti-self-sign & credential check
    raw_host = p0.get("host_home_post")
    host_post = str(raw_host).strip().upper() if raw_host not in (None, "", "UNDECLARED") else "UNDECLARED"
    anti_self_sign_alert = host_post in ("RD", "UNDECLARED")
    ind_rev = str(p5_inp.get("independent_reviewer", "") or "").strip()
    ind_dept = str(p5_inp.get("independent_reviewer_dept", "") or "").strip().upper()
    app_ref = str(p5_inp.get("approval_ref", "") or "").strip()
    app_ts = str(p5_inp.get("approval_timestamp", "") or "").strip()

    is_placeholder_rev = (
        not ind_rev
        or ind_rev.upper().startswith("TODO")
        or bool(re.search(r"\b(AI|AGENT|BOT|ANTIGRAVITY)\b", ind_rev, re.I))
    )
    valid_credentials = (
        not is_placeholder_rev
        and bool(ind_dept)
        and ind_dept != "RD"
        and bool(app_ref)
        and bool(app_ts)
    )
    if anti_self_sign_alert:
        if valid_credentials:
            gate_03_status = "PASS_INDEPENDENT_SIGNED"
        else:
            gate_03_status = "HOLD_INDEPENDENT_SIGN_REQUIRED"
            if "YS_GATE03_RD_SELF_SIGN_HOLD" not in baseline_ys:
                baseline_ys.append("YS_GATE03_RD_SELF_SIGN_HOLD")
    else:
        gate_03_status = "PASS"

    # Final decision resolution (block GO under any active assumption/unverified yellow sign)
    blocking_assumption_ys = {
        "YS_AI_PRELIMINARY_SCORE",
        "YS_ESTIMATED_BC_INVESTMENT",
        "YS_NO_TEST_TRUTH",
        "YS_NO_CAL_CLOSED",
        "YS_UNDECLARED_HOST_POST",
        "YS_NO_ACTUAL_COST_CI_ONLY",
        "YS_MIXED_QUOTE_PARTIAL_EST",
        "YS_FX_RATE_ASSUMED",
    }
    if loop_03_triggered:
        decision = "LOOP-03_TRIGGERED"
    elif gate_03_status == "HOLD_INDEPENDENT_SIGN_REQUIRED":
        decision = "HOLD_GATE_03"
    elif target_gap_triggered:
        decision = "TARGET_GAP_REPORT"
    elif cost_mode == "COST_L3" or pessimistic_payback_warning or any(
        ys in baseline_ys for ys in blocking_assumption_ys
    ):
        decision = "CONDITIONAL_GO"
    else:
        decision = "GO"

    baseline_ys = sorted(set(baseline_ys))

    p5_dir = os.path.join(run_dir, "P5")
    os.makedirs(p5_dir, exist_ok=True)
    gap_md_path = os.path.join(p5_dir, "target_gap_report.md")
    if target_gap_triggered:
        write_target_gap_md(gap_md_path, p1["assembly_part_no"], target_gap_report, proposals, cost_mode)
    elif os.path.exists(gap_md_path):
        os.remove(gap_md_path)

    result: Dict[str, Any] = {
        "generated_at": _now_iso(),
        "run_id": os.path.basename(os.path.normpath(run_dir)),
        "assembly_part_no": p1["assembly_part_no"],
        "cost_mode": cost_mode,
        "roi_track": roi_track,
        "fx_usd_cny": fx_usd_cny,
        "context_params": {
            "annual_volume_q": q_vol,
            "remaining_life_l": life_l,
            "target_saving_rate": target_rate,
            "max_payback_months": max_payback,
            "host_home_post": host_post,
        },
        "proposals": proposals,
        "mutex_resolutions": mutex_resolutions,
        "portfolio_metrics": {
            "primary_proposal_codes": [p["proposal_code"] for p in primary_props],
            "hold_backup_proposal_codes": [p["proposal_code"] for p in backup_props],
            "linear_sum_saving_pct": linear_sum_pct,
            "portfolio_net_saving_pct": net_saving_pct,
            "part_level_breakdown": part_breakdown,
        },
        "account_a": {
            "baseline_unit_cost_cny": baseline_unit_cost_cny,
            "unit_saving_cny": unit_saving_cny,
            "annual_saving_a_cny": annual_saving_a_cny,
            "effective_lifecycle_years": effective_life_years,
            "lifecycle_saving_a_gross_cny": lifecycle_saving_a_gross_cny,
            "lifecycle_saving_a_cny": lifecycle_saving_a_cny,
            "net_lifecycle_value_cny": net_lifecycle_value_cny,
        },
        "account_bc": {
            "tooling_b_cny": tooling_b_cny,
            "validation_c_cny": validation_c_cny,
            "total_investment_bc_cny": total_investment_bc_cny,
            "backup_investment_excluded_cny": backup_investment_excluded_cny,
            "bc_cost_grade_summary": bc_grade_summary,
        },
        "payback_months": payback_months,
        "breakeven_baseline_price_cny": breakeven_baseline_price_cny,
        "pessimistic_payback_warning": pessimistic_payback_warning,
        "loop_03_triggered": loop_03_triggered,
        "loop_03_reason": loop_03_reason,
        "target_gap_report": target_gap_report,
        "gate_03": {
            "host_home_post": host_post,
            "anti_self_sign_alert": anti_self_sign_alert,
            "independent_reviewer": (None if is_placeholder_rev else ind_rev) or None,
            "independent_reviewer_dept": ind_dept or None,
            "approval_ref": app_ref or None,
            "approval_timestamp": app_ts or None,
            "status": gate_03_status,
        },
        "decision": decision,
        "yellow_signs_active": baseline_ys,
    }

    out_json = os.path.join(p5_dir, "p5_roi_decision.json")
    out_md = os.path.join(p5_dir, "p5_roi_decision.md")
    write_p5_md(out_md, result)

    # Sync final outputs in-place with authoritative P5 result (eliminating P4_PREVIEW_PENDING_P5)
    deliv = p4_manifest.get("deliverables", {}) if isinstance(p4_manifest, dict) else {}
    fx_xlsx = deliv.get("xlsx", "")
    fx_md = deliv.get("md", "")
    if fx_xlsx and fx_md and os.path.isfile(fx_xlsx) and os.path.isfile(fx_md):
        if P4_SCRIPT_DIR not in sys.path:
            sys.path.insert(0, P4_SCRIPT_DIR)
        from p4_evaluator_exporter import sync_final_deliverables_with_p5  # noqa: E402
        sync_info = sync_final_deliverables_with_p5(run_dir, result)
        result["synced_final_deliverables"] = sync_info

    with open(out_json, "w", encoding="utf-8") as fp:
        json.dump(result, fp, ensure_ascii=False, indent=2)
    return result


def write_target_gap_md(
    out_path: str,
    assy_no: str,
    gap: Dict[str, Any],
    proposals: List[Dict[str, Any]],
    cost_mode: str,
) -> None:
    lines = [
        f"# 《VAVE 目标降本缺口报告 (`TARGET_GAP_REPORT`)》— `{assy_no}`",
        "",
        f"- **成本模式**：`{cost_mode}`",
        f"- **目标单件降本率**：`{gap['target_saving_rate']*100:.2f}%`",
        f"- **当前去重可达成净降幅（主推组合）**：`{gap['achieved_net_saving_pct']*100:.2f}%`",
        f"- **客观缺口**：`{gap['gap_pct']*100:.2f}%`（严格禁止线性叠算、跨互斥组重复计入或编造降幅凑数）",
        f"- **互斥冻结备选提案 (`HOLD_BACKUP`)**：`{gap['hold_backup_proposals'] or '无'}`",
        "",
        "## 主推 vs 互斥备选明细",
        "| 提案编码 | 互斥组 | 组合状态 | 单包去重降幅% | 模具 B (CNY) | 验证 C (CNY) |",
        "|---|---|---|---|---|---|",
    ]
    for p in proposals:
        lines.append(
            f"| `{p['proposal_code']}` | `{p['mutex_group'] or '独立'}` | `{p['selection_status']}` | "
            f"{p['proposal_net_saving_pct']*100:.2f}% | {p['tooling_b_cny']:,.2f} | {p['validation_c_cny']:,.2f} |"
        )
    lines.extend(["", "## 需外部放宽边界或管理层决策事项"])
    for idx, rec in enumerate(gap.get("recommended_external_permissions", []), start=1):
        lines.append(f"{idx}. {rec}")
    with open(out_path, "w", encoding="utf-8") as fp:
        fp.write("\n".join(lines) + "\n")


def write_p5_md(out_path: str, res: Dict[str, Any]) -> None:
    pm = res["portfolio_metrics"]
    aa = res["account_a"]
    bc = res["account_bc"]
    pb = res["payback_months"]
    ctx = res["context_params"]
    g3 = res["gate_03"]

    lines = [
        f"# P5 双轨三账 ROI 与组合决策报告 — `{res['assembly_part_no']}`",
        "",
        f"- **综合决策结论 (`decision`)**：**`{res['decision']}`**",
        f"- **成本模式 / ROI 轨道**：`{res['cost_mode']}` / `{res['roi_track']}`",
        f"- **商业前提**：年量 `Q={ctx['annual_volume_q']:,.0f}` 台/年 | 生命周期 `L={ctx['remaining_life_l']:.1f}` 年 | 目标降本 `{ctx['target_saving_rate']*100:.2f}%` | 回收期上限 `{ctx['max_payback_months']:.1f}` 月",
        f"- **去重净降幅 vs 线性合计**：组合去重净降幅 **`{pm['portfolio_net_saving_pct']*100:.2f}%`**（主推线性和 `{pm['linear_sum_saving_pct']*100:.2f}%`，已按 `MUTEX-*` 唯一主推 + 同件乘法衰减去重）",
        f"- **B+C 一次性总投入（仅主推组合）**：`{bc['total_investment_bc_cny']:,.2f} CNY`（B 模具 `{bc['tooling_b_cny']:,.2f}` + C 验证 `{bc['validation_c_cny']:,.2f}`；已剔除 `HOLD_BACKUP` 重复投入 `{bc['backup_investment_excluded_cny']:,.2f} CNY`；数据属性：`{bc.get('bc_cost_grade_summary', 'ESTIMATED_ENGINEERING')}`）",
    ]
    if res["cost_mode"] in TRACK_A_MODES:
        lines.extend([
            f"- **A 账收益**：基线单价 `{aa['baseline_unit_cost_cny']:,.2f} CNY` | 单车净降本 `{aa['unit_saving_cny']:,.2f} CNY` | 年化毛降本 `{aa['annual_saving_a_cny']:,.2f} CNY` | 扣除周期后有效寿命 `{aa.get('effective_lifecycle_years', ctx['remaining_life_l']):.2f}` 年净收益 `{aa['net_lifecycle_value_cny']:,.2f} CNY`",
            f"- **静态回收期敏感性（月）**：基准(`1.00×`) **`{pb['base_100pct']}`** | 保守(`0.85×`) **`{pb['conservative_85pct']}`** | 悲观(`0.70×`) **`{pb['pessimistic_70pct']}`** | 极压(`0.48×`) `{pb['sop_e3_stress_48pct']}` | 投资+30%(`1.30×B+C`) **`{pb.get('bc_overrun_130pct')}`**",
        ])
    else:
        lines.extend([
            "- **Track B 防编造锁定 (`COST_L3`)**：上游无合同/目标 CNY 单价，**严禁编造人民币降本额与回收期月数**（A 账与回收期均标 `N/A (None)`），强制维持 `YS_NO_ACTUAL_COST_CI_ONLY`。",
            f"- **盈亏平衡总成基准单价门槛 $P_{{\\text{{breakeven}}}}$**：**`{res['breakeven_baseline_price_cny']:,.2f} CNY`**（当采购核实总成实际单价 $\\ge$ 该门槛时，基准 `1.0×` 回收期满足 $\\le {ctx['max_payback_months']:.1f}$ 月）"
            if res["breakeven_baseline_price_cny"] is not None
            else "- **盈亏平衡总成基准单价门槛**：无法计算（有效净降幅或 B+C 分母为 0）",
        ])

    lines.extend([
        f"- **`GATE-03` 防自签门禁**：主持岗位 `{g3['host_home_post']}` -> `{g3['status']}`"
        + (f"（独立复核：{g3['independent_reviewer']} / {g3['independent_reviewer_dept']}）" if g3["independent_reviewer"] else ""),
        f"- **激活诚实黄签**：`{', '.join(res['yellow_signs_active']) or '无'}`",
        "",
        "## 提案包 (`PROP-xx`) 互斥消歧与财务明细",
        "| 提案编码 | 纳入创意 | 互斥组 | 组合状态 | 计入组合 | 单包去重降幅% | 模具 B (CNY) | 验证 C (CNY) | 周期(月) | 伴随增本风险 |",
        "|---|---|---|---|---|---|---|---|---|---|",
    ])
    for p in res["proposals"]:
        risks = "; ".join(p["offsetting_cost_risks"]) or "—"
        lt = f"{p['lead_time_months']:.1f}" if p["lead_time_months"] is not None else "—"
        lines.append(
            f"| `{p['proposal_code']}` | `{', '.join(p['idea_ids'])}` | `{p['mutex_group'] or '独立'}` | "
            f"`{p['selection_status']}` | `{p['included_in_portfolio']}` | {p['proposal_net_saving_pct']*100:.2f}% | "
            f"{p['tooling_b_cny']:,.2f} | {p['validation_c_cny']:,.2f} | {lt} | {risks} |"
        )

    if res["loop_03_triggered"]:
        lines.extend(["", f"## `LOOP-03` 回环触发说明", f"- {res['loop_03_reason']}"])
    if res["target_gap_report"]["triggered"]:
        tg = res["target_gap_report"]
        lines.extend([
            "",
            "## `TARGET_GAP_REPORT` 目标缺口警示",
            f"- 达成 `{tg['achieved_net_saving_pct']*100:.2f}%` < 目标 `{tg['target_saving_rate']*100:.2f}%`，缺口 **`{tg['gap_pct']*100:.2f}%`**（详见同目录 `target_gap_report.md`）。",
        ])

    with open(out_path, "w", encoding="utf-8") as fp:
        fp.write("\n".join(lines) + "\n")


def main() -> int:
    parser = argparse.ArgumentParser(description="VAVE P5 Dual-Track ROI & Decision Engine")
    parser.add_argument("--run-dir", required=True)
    parser.add_argument("--p5-input", default=None, help="Optional P5 supplementary input JSON")
    parser.add_argument("--fx-usd-cny", type=float, default=DEFAULT_FX_USD_CNY)
    args = parser.parse_args()

    try:
        res = run_p5(args.run_dir, p5_input_path=args.p5_input, fx_usd_cny=args.fx_usd_cny)
    except Exception as exc:
        print(f"BLOCKED/ERROR: {exc}")
        return 2

    print(
        f"PASS: P5 decision={res['decision']} track={res['roi_track']} "
        f"net_saving={res['portfolio_metrics']['portfolio_net_saving_pct']*100:.2f}% "
        f"inv_bc={res['account_bc']['total_investment_bc_cny']:.2f} CNY"
    )
    return 0


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
