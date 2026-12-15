# -*- coding: utf-8 -*-
"""
P1 四段式标准成本与占比基线引擎（严禁静默兜底 / 严格守恒 / 逐行溯源）。
"""

from __future__ import annotations

import argparse
import json
import os
import sys
from datetime import datetime, timezone
from typing import Any, Dict, List

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
QA_SCRIPT_DIR = os.path.abspath(os.path.join(SCRIPT_DIR, "..", "..", "vave-qa-gatekeeper", "scripts"))
for _d in (SCRIPT_DIR, QA_SCRIPT_DIR):
    if _d not in sys.path:
        sys.path.insert(0, _d)

from p0_input_validator import COST_DICT, detect_bop_keyword, has_direct_quote
from contamination_guard import verify_upstream_gate_integrity

BATCH_COATING_FAMILIES: Dict[str, str] = {
    "电泳": "ED",
    "电泳黑": "ED",
    "喷粉": "POWDER",
    "喷漆": "PAINT",
    "磷化": "PHOS",
    "阳极氧化": "ANODIZE",
}

def _resolve_coating_context(l1: Dict[str, Any], ctx: Dict[str, Any], yellow_signs: List[str], warnings: List[str]) -> tuple[str, str]:
    explicit_l1 = (l1.get("coating_context") or "").strip().upper()
    explicit_ctx = (ctx.get("coating_context") or "").strip().upper()
    explicit = explicit_l1 or explicit_ctx
    if explicit:
        if explicit not in COST_DICT["coating_context_factors"]:
            raise ValueError(f"UNKNOWN_COATING_CONTEXT: 非法涂装场景 '{explicit}'，仅支持 STANDALONE_RACK / BIW_IMMERSION")
        return explicit, "EXPLICIT_CONFIG"
    if l1.get("finish_intent") and l1.get("finish_intent") != "无":
        if "YS_COATING_CONTEXT_DEFAULT" not in yellow_signs:
            yellow_signs.append("YS_COATING_CONTEXT_DEFAULT")
        warnings.append("COATING_CONTEXT_DEFAULTED: 未显式声明 coating_context，按 STANDALONE_RACK (1.00) 保守测算")
    return "STANDALONE_RACK", "DEFAULT_STANDALONE_RACK"


def _extract_cbd_split(item: Dict[str, Any], qty: float, yellow_signs: List[str]) -> tuple[float, float, float, float, bool]:
    """解析实价行可选 CBD 分项 (mat/proc/finish)；若明细与总价矛盾 >1% 立即阻断，无拆项时归入 bop_or_assy 并按需挂黄签。"""
    u_cost = float(item["unit_cost_cny"])
    m_u = item.get("mat_cost_cny")
    p_u = item.get("proc_cost_cny")
    f_u = item.get("finish_cost_cny")
    if m_u is not None or p_u is not None or f_u is not None:
        m_v = float(m_u or 0.0)
        p_v = float(p_u or 0.0)
        f_v = float(f_u or 0.0)
        if m_u is not None and p_u is not None:
            if abs((m_v + p_v + f_v) - u_cost) > max(0.01 * u_cost, 1e-4):
                raise ValueError(
                    f"CBD_SUM_MISMATCH: {item.get('part_no')} 实价 {u_cost} 与 CBD 分项之和 {m_v + p_v + f_v:.4f} 偏差超 1%，严禁静默丢弃"
                )
            return round(m_v * qty, 6), round(p_v * qty, 6), round(f_v * qty, 6), 0.0, True
        if f_u is not None and 0.0 < f_v < u_cost:
            rem = max(0.0, u_cost - f_v)
            return 0.0, 0.0, round(f_v * qty, 6), round(rem * qty, 6), True
        if f_u is not None and f_v >= u_cost:
            raise ValueError(f"CBD_SUM_MISMATCH: {item.get('part_no')} finish_cost_cny={f_v} >= unit_cost_cny={u_cost}")

    if item.get("make_or_buy") == "自制件" and item.get("finish_intent") and item.get("finish_intent") != "无":
        if "YS_ESTIMATED_COST_SPLIT" not in yellow_signs:
            yellow_signs.append("YS_ESTIMATED_COST_SPLIT")
    return 0.0, 0.0, 0.0, round(u_cost * qty, 6), False


def _now_iso() -> str:
    return datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")


def run_p1(run_dir: str) -> Dict[str, Any]:
    verify_upstream_gate_integrity(run_dir, "P0")

    with open(os.path.join(run_dir, "P0", "p0_inspection.json"), "r", encoding="utf-8") as fp:
        p0 = json.load(fp)

    grp = p0["target_group"]
    l1 = grp["l1"]
    non_leaf_subs = grp.get("non_leaf_subs", grp.get("l2_subs", []))
    leaves = grp["leaf_parts"]
    max_depth = grp["max_depth"]
    cost_mode = p0["cost_mode"]
    anchor = p0["context"].get("total_cost_anchor") or l1.get("unit_cost_cny")

    lines: List[Dict[str, Any]] = []
    yellow_signs = list(p0.get("yellow_signs", []))
    warnings: List[str] = []
    p0_ctx = p0.get("context", {})
    coating_ctx, coating_ctx_src = _resolve_coating_context(l1, p0_ctx, yellow_signs, warnings)
    coating_factor, coating_dict_ref = COST_DICT["coating_context_factors"][coating_ctx]

    l1_fin = l1.get("finish_intent") or ""
    l1_fin_family = BATCH_COATING_FAMILIES.get(l1_fin)
    dedup_finish_areas: Dict[str, float] = {}
    anchor_variance_cny: float | None = None

    def _append_direct_quote_leaf(lp: Dict[str, Any]) -> None:
        qty_p = float(lp.get("qty_per_parent") or 1.0)
        qty = float(lp.get("cumulative_qty") or qty_p)
        ext = float(lp["unit_cost_cny"]) * qty
        l2_id = lp.get("top_l2_sub_id") or (lp["parent_part_no"] if max_depth >= 3 else l1["part_no"])
        m_c, p_c, f_c, b_c, has_cbd = _extract_cbd_split(lp, qty, yellow_signs)
        lines.append({
            "part_no": lp["part_no"],
            "part_name": lp["part_name"],
            "l2_sub_id": l2_id,
            "bom_level": lp["bom_level"],
            "category": lp["make_or_buy"],
            "qty": qty,
            "qty_per_parent": qty_p,
            "cumulative_qty": qty,
            "safety_reg_flag": lp["safety_reg_flag"],
            "visibility_zone": lp["visibility_zone"],
            "mat_cost": m_c,
            "proc_cost": p_c,
            "finish_cost": f_c,
            "bop_or_assy": b_c,
            "est_index": round(ext, 6),
            "quote_basis": "DIRECT_QUOTE",
            "effective_cost_cny": round(ext, 4),
            "evidence_source": f"INPUT:RD-BOM输入表!P{lp['row_idx']} ({lp['cost_source']})" + ("; CBD分项拆解" if has_cbd else ""),
            "note": f"{cost_mode} 直用实价" + (" (含CBD分项)" if has_cbd else ""),
        })

    def _append_estimated_leaf(lp: Dict[str, Any]) -> None:
        qty_p = float(lp.get("qty_per_parent") or 1.0)
        qty = float(lp.get("cumulative_qty") or qty_p)
        l2_id = lp.get("top_l2_sub_id") or (lp["parent_part_no"] if max_depth >= 3 else l1["part_no"])
        if lp["make_or_buy"] == "外购BOP":
            hit = detect_bop_keyword(lp["part_no"])
            if not hit:
                raise ValueError(f"BLOCKED: BOP件 {lp['part_no']} 未命中词根字典，严禁静默兜底！")
            kw, _, unit_p = hit
            bop_tot = unit_p * qty
            qty_disp = str(int(qty)) if qty.is_integer() else f"{qty:g}"
            lines.append({
                "part_no": lp["part_no"],
                "part_name": lp["part_name"],
                "l2_sub_id": l2_id,
                "bom_level": lp["bom_level"],
                "category": "外购BOP",
                "qty": qty,
                "qty_per_parent": qty_p,
                "cumulative_qty": qty,
                "safety_reg_flag": lp["safety_reg_flag"],
                "visibility_zone": lp["visibility_zone"],
                "mat_cost": 0.0,
                "proc_cost": 0.0,
                "finish_cost": 0.0,
                "bop_or_assy": round(bop_tot, 6),
                "est_index": round(bop_tot, 6),
                "quote_basis": "FOUR_SEGMENT_EST",
                "evidence_source": f"DICT:bop_keywords.{kw}; {lp['evidence_source']}",
                "note": f"BOP字典[{kw}]({unit_p:.2f}×{qty_disp})",
            })
            return

        mat_grade = lp["material_grade"]
        proc_key = lp["process_family"]
        fin_key = lp["finish_intent"]
        if mat_grade not in COST_DICT["materials"]:
            raise ValueError(f"BLOCKED: 材料 {mat_grade} 未在字典维护")
        if proc_key not in COST_DICT["process"] or proc_key not in COST_DICT["process_ref_basis"]:
            raise ValueError(f"BLOCKED: 工艺 {proc_key} 未在字典维护")
        if fin_key not in COST_DICT["finish"]:
            raise ValueError(f"BLOCKED: 表面处理 {fin_key} 未在字典维护")

        p_mat, p_scrap, is_hss = COST_DICT["materials"][mat_grade]
        eta, k_base, k_hole, k_hss, k_thick = COST_DICT["process"][proc_key]
        ref_mat_rate, base_cycle_fee, _ = COST_DICT["process_ref_basis"][proc_key]

        net_wt_tot = lp["unit_net_wt_kg"] * qty
        gross_wt = net_wt_tot / eta
        mat_cost = gross_wt * p_mat - (gross_wt - net_wt_tot) * p_scrap

        holes = lp["hole_count"] or 0.0
        thick = lp["thickness_mm"] or 0.0
        holes_eff = (
            min(holes, 10.0)
            + max(0.0, min(holes - 10.0, 20.0)) * 0.4
            + max(0.0, holes - 30.0) * 0.1
        )
        k_hole_inc = min(0.45, k_hole * holes_eff)
        k_dyn = k_base + k_hole_inc + (k_hss if is_hss else 0.0) + (k_thick if thick > 1.5 else 0.0)
        proc_cost = (gross_wt * ref_mat_rate * k_dyn) + (qty * base_cycle_fee)

        tooling_amort = 0.0
        if lp.get("tooling_cost_cny") is not None and float(lp["tooling_cost_cny"]) > 0:
            q_vol = float(p0_ctx.get("annual_volume_q") or 0.0)
            life_l = float(p0_ctx.get("remaining_life_l") or 0.0)
            if q_vol <= 0 or life_l <= 0:
                raise ValueError(f"INVALID_TOOLING_AMORTIZATION_CONTEXT: {lp['part_no']} 含模具费用但年产量Q或生命周期L无效")
            tooling_amort = float(lp["tooling_cost_cny"]) / (q_vol * life_l)
            proc_cost += tooling_amort

        hole_note = ""
        if proc_key in ("stamping", "stamping_overmold") and lp["hole_count"] is None:
            if "YS_HOLE_COUNT_UNSPECIFIED" not in yellow_signs:
                yellow_signs.append("YS_HOLE_COUNT_UNSPECIFIED")
            hole_note = "; hole_count未公开按0保守估算(YS_HOLE_COUNT_UNSPECIFIED)"
            warnings.append(f"GEOMETRY_DEFAULT:{lp['part_no']} 冲压hole_count缺失按0保守估算")
        elif (k_hole > 0 and lp["hole_count"] is None) or (k_thick > 0 and lp["thickness_mm"] is None):
            if "YS_GEOMETRY_PARAM_UNSPECIFIED" not in yellow_signs:
                yellow_signs.append("YS_GEOMETRY_PARAM_UNSPECIFIED")
            hole_note = "; 次级几何参数(hole_count/thickness_mm)未填按0保守估算(YS_GEOMETRY_PARAM_UNSPECIFIED)"
            warnings.append(f"GEOMETRY_DEFAULT:{lp['part_no']}({proc_key}) 缺hole_count/thickness_mm按0保守估算")

        fin_cost = 0.0
        fin_note = ""
        area_tot = (lp["surface_area_m2"] or 0.0) * qty
        ev_parts = [
            f"DICT:materials.{mat_grade}",
            f"DICT:process.{proc_key}",
            f"DICT:process_ref_basis.{proc_key}",
        ]
        if tooling_amort > 0:
            ev_parts.append(f"CALC:tooling_amort={tooling_amort:.4f}")
        if fin_key != "无":
            fin_fam = BATCH_COATING_FAMILIES.get(fin_key)
            if l1_fin_family is not None and fin_fam == l1_fin_family:
                dedup_finish_areas[l1_fin] = dedup_finish_areas.get(l1_fin, 0.0) + area_tot
                fin_note = f"{l1_fin}归并总成去重"
            else:
                r_fin = COST_DICT["finish"][fin_key]
                fin_cost = area_tot * r_fin
                fin_note = fin_key
                ev_parts.append(f"DICT:finish.{fin_key}")

        tot = mat_cost + proc_cost + fin_cost
        row_obj: Dict[str, Any] = {
            "part_no": lp["part_no"],
            "part_name": lp["part_name"],
            "l2_sub_id": l2_id,
            "bom_level": lp["bom_level"],
            "category": lp["make_or_buy"],
            "qty": qty,
            "qty_per_parent": qty_p,
            "cumulative_qty": qty,
            "safety_reg_flag": lp["safety_reg_flag"],
            "visibility_zone": lp["visibility_zone"],
            "mat_cost": round(mat_cost, 6),
            "proc_cost": round(proc_cost, 6),
            "finish_cost": round(fin_cost, 6),
            "bop_or_assy": 0.0,
            "est_index": round(tot, 6),
            "quote_basis": "FOUR_SEGMENT_EST",
            "evidence_source": f"{'; '.join(ev_parts)}; {lp['evidence_source']}",
            "note": f"k={k_dyn:.2f}(ref={ref_mat_rate:.1f})" + (f"; {fin_note}" if fin_note else "") + hole_note,
        }
        if tooling_amort > 0:
            row_obj["tooling_amort_cny"] = round(tooling_amort, 6)
        lines.append(row_obj)

    def _append_sub_and_l1_process_rows(direct_only: bool) -> None:
        if max_depth >= 3:
            for sub in non_leaf_subs:
                sub_l2_id = sub.get("top_l2_sub_id") or (sub["part_no"] if sub["bom_level"] == 2 else l1["part_no"])
                sub_qty_p = float(sub.get("qty_per_parent") or 1.0)
                sub_qty = float(sub.get("cumulative_qty") or sub_qty_p)
                sub_cat = f"L{sub['bom_level']}组装工序"
                if has_direct_quote(sub):
                    sub_fee = float(sub["unit_cost_cny"]) * sub_qty
                    ev_sub = f"INPUT:RD-BOM输入表!P{sub['row_idx']} ({sub['cost_source']})"
                    note_sub = f"L{sub['bom_level']}子组件实价组装费"
                    q_basis = "DIRECT_QUOTE"
                elif direct_only:
                    continue
                else:
                    proc_k = (sub.get("process_family") or "assembly").strip()
                    if proc_k not in COST_DICT["assembly_generic"]:
                        raise ValueError(
                            f"UNKNOWN_SUBASSY_PROCESS: 子组件 {sub['part_no']} 主工艺 '{proc_k}' 未录入 assembly_generic 字典，严禁静默兜底"
                        )
                    base_sub = COST_DICT["assembly_generic"][proc_k]
                    w_cnt = sub.get("weld_count") or 0.0
                    sub_fee = (base_sub + w_cnt * COST_DICT["assembly"]["spot_weld_unit"]) * sub_qty
                    ev_sub = f"DICT:assembly_generic.{proc_k}; {sub['evidence_source']}"
                    note_sub = f"L{sub['bom_level']}通用子组件组装费(防重,YS_GENERIC_SUBASSY_RATE)"
                    q_basis = "FOUR_SEGMENT_EST"
                    if "YS_GENERIC_SUBASSY_RATE" not in yellow_signs:
                        yellow_signs.append("YS_GENERIC_SUBASSY_RATE")
                lines.append({
                    "part_no": f"PROC-{sub['part_no']}",
                    "part_name": f"{sub['part_name']}装配工序",
                    "l2_sub_id": sub_l2_id,
                    "bom_level": sub["bom_level"],
                    "category": sub_cat,
                    "qty": sub_qty,
                    "qty_per_parent": sub_qty_p,
                    "cumulative_qty": sub_qty,
                    "safety_reg_flag": sub["safety_reg_flag"],
                    "visibility_zone": sub["visibility_zone"],
                    "mat_cost": 0.0,
                    "proc_cost": 0.0,
                    "finish_cost": 0.0,
                    "bop_or_assy": round(sub_fee, 6),
                    "est_index": round(sub_fee, 6),
                    "quote_basis": q_basis,
                    "evidence_source": ev_sub,
                    "note": note_sub,
                })

        welds = l1.get("weld_count") or 0.0
        l1_qty_p = float(l1.get("qty_per_parent") or 1.0)
        l1_qty = float(l1.get("cumulative_qty") or l1_qty_p)
        ctx_anchor = p0_ctx.get("total_cost_anchor")
        l1_is_assy_fee = has_direct_quote(l1) and (ctx_anchor is not None and float(l1["unit_cost_cny"]) < float(ctx_anchor))
        if l1_is_assy_fee:
            assy_fee = float(l1["unit_cost_cny"]) * l1_qty
            lines.append({
                "part_no": f"PROC-{l1['part_no']}-ASSY",
                "part_name": f"{l1['part_name']}实价装焊与EOL工序",
                "l2_sub_id": l1["part_no"],
                "bom_level": 1,
                "category": "总成工序",
                "qty": l1_qty,
                "qty_per_parent": l1_qty_p,
                "cumulative_qty": l1_qty,
                "safety_reg_flag": l1["safety_reg_flag"],
                "visibility_zone": l1["visibility_zone"],
                "mat_cost": 0.0,
                "proc_cost": 0.0,
                "finish_cost": 0.0,
                "bop_or_assy": round(assy_fee, 6),
                "est_index": round(assy_fee, 6),
                "quote_basis": "DIRECT_QUOTE",
                "evidence_source": f"INPUT:RD-BOM输入表!P{l1['row_idx']} ({l1['cost_source']})",
                "note": "总成实价装焊/EOL工序",
            })
        elif not direct_only:
            if welds > 0 or l1["process_family"] in ("welding", "assembly", "assembly_mech", "assembly_elec", "assembly_eol", "wire_harness", "electronic_assy"):
                base_fee = COST_DICT["assembly"]["assy_eol_base"]
                w_fee = (welds * COST_DICT["assembly"]["spot_weld_unit"] + base_fee) * l1_qty
                lines.append({
                    "part_no": f"PROC-{l1['part_no']}-ASSY",
                    "part_name": f"{l1['part_name']}装焊/联调与EOL检具",
                    "l2_sub_id": l1["part_no"],
                    "bom_level": 1,
                    "category": "总成工序",
                    "qty": l1_qty,
                    "qty_per_parent": l1_qty_p,
                    "cumulative_qty": l1_qty,
                    "safety_reg_flag": l1["safety_reg_flag"],
                    "visibility_zone": l1["visibility_zone"],
                    "mat_cost": 0.0,
                    "proc_cost": 0.0,
                    "finish_cost": 0.0,
                    "bop_or_assy": round(w_fee, 6),
                    "est_index": round(w_fee, 6),
                    "quote_basis": "FOUR_SEGMENT_EST",
                    "evidence_source": f"DICT:assembly.assy_eol_base; {l1['evidence_source']}",
                    "note": f"焊点{int(welds)}×0.35 + EOL基准{base_fee}",
                })

        for fin_name, fin_area in dedup_finish_areas.items():
            if fin_area <= 0:
                continue
            if fin_name not in COST_DICT["finish"]:
                raise ValueError(f"UNKNOWN_FINISH_INTENT: 总成去重表面处理 '{fin_name}' 未录入字典")
            fam_code = BATCH_COATING_FAMILIES.get(fin_name, "COAT")
            base_rate = COST_DICT["finish"][fin_name]
            eff_factor = coating_factor if fam_code == "ED" else 1.0
            fin_tot = fin_area * base_rate * eff_factor
            ev_fin = f"DICT:finish.{fin_name}; CALC:dedup_area={fin_area:.4f}"
            note_fin = f"去重总表面积 {fin_area:.2f} m2"
            if fam_code == "ED":
                ev_fin += f"; DICT:coating_context_factors.{coating_ctx}"
                note_fin += f" (场景={coating_ctx}, 系数={eff_factor:.2f})"
            lines.append({
                "part_no": f"PROC-{l1['part_no']}-{fam_code}",
                "part_name": f"总成整件{fin_name}(去重归集)",
                "l2_sub_id": l1["part_no"],
                "bom_level": 1,
                "category": "总成工序",
                "qty": l1_qty,
                "qty_per_parent": l1_qty_p,
                "cumulative_qty": l1_qty,
                "safety_reg_flag": "N",
                "visibility_zone": l1["visibility_zone"],
                "mat_cost": 0.0,
                "proc_cost": 0.0,
                "finish_cost": round(fin_tot, 6),
                "bop_or_assy": 0.0,
                "est_index": round(fin_tot, 6),
                "quote_basis": "FOUR_SEGMENT_EST",
                "evidence_source": ev_fin,
                "note": note_fin,
            })

    if cost_mode == "COST_L1":
        for lp in leaves:
            _append_direct_quote_leaf(lp)
        _append_sub_and_l1_process_rows(direct_only=True)

        parts_sum = sum(x["est_index"] for x in lines)
        if anchor is not None:
            diff = float(anchor) - parts_sum
            tol = max(0.5, 0.005 * float(anchor))
            if diff > tol:
                anchor_variance_cny = round(diff, 4)
                l1_qty_p = float(l1.get("qty_per_parent") or 1.0)
                l1_qty = float(l1.get("cumulative_qty") or l1_qty_p)
                lines.append({
                    "part_no": f"PROC-{l1['part_no']}-ASSY-VARIANCE",
                    "part_name": f"{l1['part_name']}总成未拆项装焊/涂装/管理差额",
                    "l2_sub_id": l1["part_no"],
                    "bom_level": 1,
                    "category": "总成工序",
                    "qty": l1_qty,
                    "qty_per_parent": l1_qty_p,
                    "cumulative_qty": l1_qty,
                    "safety_reg_flag": l1["safety_reg_flag"],
                    "visibility_zone": l1["visibility_zone"],
                    "mat_cost": 0.0,
                    "proc_cost": 0.0,
                    "finish_cost": 0.0,
                    "bop_or_assy": round(diff, 6),
                    "est_index": round(diff, 6),
                    "quote_basis": "ANCHOR_VARIANCE",
                    "effective_cost_cny": round(diff, 4),
                    "evidence_source": f"CALC:total_anchor({float(anchor):.2f})-parts_sum({parts_sum:.2f})={diff:.2f}",
                    "note": "COST_L1 总成锚点与分件实价汇总差额 (YS_L1_ANCHOR_VARIANCE_UNSPECIFIED)",
                })
                if "YS_L1_ANCHOR_VARIANCE_UNSPECIFIED" not in yellow_signs:
                    yellow_signs.append("YS_L1_ANCHOR_VARIANCE_UNSPECIFIED")
            elif -diff > tol:
                anchor_variance_cny = round(diff, 4)
                if "YS_L1_ANCHOR_VARIANCE_UNSPECIFIED" not in yellow_signs:
                    yellow_signs.append("YS_L1_ANCHOR_VARIANCE_UNSPECIFIED")

        est_sum = sum(x["est_index"] for x in lines)
        for x in lines:
            x["ci_share"] = round(x["est_index"] / est_sum, 8) if est_sum else 0.0

    elif cost_mode == "COST_L1_MIXED":
        for lp in leaves:
            if has_direct_quote(lp):
                _append_direct_quote_leaf(lp)
            else:
                _append_estimated_leaf(lp)
        _append_sub_and_l1_process_rows(direct_only=False)
        if "YS_MIXED_QUOTE_PARTIAL_EST" not in yellow_signs:
            yellow_signs.append("YS_MIXED_QUOTE_PARTIAL_EST")

        est_sum = sum(x["est_index"] for x in lines)
        direct_sum = sum(x["est_index"] for x in lines if x.get("quote_basis") == "DIRECT_QUOTE")
        rem_est_sum = sum(x["est_index"] for x in lines if x.get("quote_basis") != "DIRECT_QUOTE")
        if anchor is not None and direct_sum > float(anchor) + max(0.5, 0.005 * float(anchor)):
            raise ValueError(
                f"MIXED_DIRECT_QUOTE_EXCEEDS_ANCHOR: COST_L1_MIXED 实价叶件小计 {direct_sum:.2f} 已超过总成锚点 {float(anchor):.2f}，无法在无总价重构下归一化剩余估算件！"
            )
        for x in lines:
            ci = x["est_index"] / est_sum if est_sum else 0.0
            x["ci_share"] = round(ci, 8)
            if x.get("quote_basis") == "DIRECT_QUOTE":
                x["effective_cost_cny"] = round(x["est_index"], 4)
            elif anchor is not None and float(anchor) > direct_sum and rem_est_sum > 0:
                rem_anchor = float(anchor) - direct_sum
                x["effective_cost_cny"] = round(rem_anchor * (x["est_index"] / rem_est_sum), 4)
            else:
                x["effective_cost_cny"] = round(x["est_index"], 4)
                warnings.append(f"COST_L1_MIXED_UNSCALED:{x['part_no']} 无剩余总成锚点，暂按原始估算参考指数记账")

    else:
        for lp in leaves:
            _append_estimated_leaf(lp)
        _append_sub_and_l1_process_rows(direct_only=False)
        est_sum = sum(x["est_index"] for x in lines)
        for x in lines:
            ci = x["est_index"] / est_sum if est_sum else 0.0
            x["ci_share"] = round(ci, 8)
            x["effective_cost_cny"] = round(anchor * ci, 4) if cost_mode == "COST_L2" and anchor is not None else None

    l2_summary: Dict[str, float] = {}
    for x in lines:
        sub_id = x["l2_sub_id"]
        l2_summary[sub_id] = round(l2_summary.get(sub_id, 0.0) + x["ci_share"], 8)

    result = {
        "generated_at": _now_iso(),
        "assembly_part_no": l1["part_no"],
        "module": l1["module"],
        "max_depth": max_depth,
        "analysis_level": p0["analysis_level"],
        "cost_mode": cost_mode,
        "coating_context": coating_ctx,
        "coating_context_factor": coating_factor,
        "coating_context_source": f"{coating_ctx_src}; {coating_dict_ref}",
        "total_anchor_cny": anchor if cost_mode in ("COST_L1", "COST_L1_MIXED", "COST_L2") else None,
        "anchor_variance_cny": anchor_variance_cny,
        "est_index_sum": round(est_sum, 6),
        "ci_sum": round(sum(x["ci_share"] for x in lines), 8),
        "yellow_signs": yellow_signs,
        "warnings": list(dict.fromkeys(warnings)),
        "l2_summary": l2_summary,
        "lines": lines,
    }
    return result


def write_p1_md(out_path: str, res: Dict[str, Any]) -> None:
    lines = [
        f"# P1 四段式成本基线报告 — `{res['assembly_part_no']}`",
        "",
        f"- **成本模式**：`{res['cost_mode']}` | **主分析层级**：`{res['analysis_level']}` | **涂装场景**：`{res.get('coating_context', 'STANDALONE_RACK')} (×{res.get('coating_context_factor', 1.0):.2f})` | **明细行数**：`{len(res['lines'])}`",
        f"- **参考指数合计**：`{res['est_index_sum']:.4f}`（注意：`COST_L3` 下严禁宣称为合同人民币单价）" + (f" | **锚点差额(CNY)**：`{res['anchor_variance_cny']:.2f}`" if res.get("anchor_variance_cny") is not None else ""),
        f"- **激活黄签**：`{', '.join(res['yellow_signs']) or '无'}`",
        "",
        "## L2 子组件成本占比汇总",
        "| 子组件/工序组 | 成本占比 CI_sub |",
        "|---|---|",
    ]
    for k, v in res["l2_summary"].items():
        lines.append(f"| `{k}` | {v*100:.2f}% |")
    lines.extend([
        "",
        "## 底层物理件与工序四段式明细",
        "| 件号 | 名称 | L2归属 | 属性 | 材料 | 加工 | 表面处理(Q列) | BOP/组装 | 参考指数 | CI占比 | 生效单价(CNY) | 来源溯源 |",
        "|---|---|---|---|---|---|---|---|---|---|---|---|",
    ])
    for x in res["lines"]:
        eff = f"{x['effective_cost_cny']:.2f}" if x["effective_cost_cny"] is not None else "仅占比(L3防编造)"
        lines.append(
            f"| `{x['part_no']}` | {x['part_name']} | `{x['l2_sub_id']}` | {x['category']} | "
            f"{x['mat_cost']:.3f} | {x['proc_cost']:.3f} | {x['finish_cost']:.3f} | {x['bop_or_assy']:.3f} | "
            f"{x['est_index']:.3f} | {x['ci_share']*100:.2f}% | {eff} | `{x['evidence_source']}` |"
        )
    with open(out_path, "w", encoding="utf-8") as fp:
        fp.write("\n".join(lines) + "\n")


def main() -> int:
    parser = argparse.ArgumentParser(description="VAVE P1 4-segment cost baseline engine")
    parser.add_argument("--run-dir", required=True, help="Path to outputs/audit_trail/<run_id>")
    args = parser.parse_args()

    p1_dir = os.path.join(args.run_dir, "P1")
    os.makedirs(p1_dir, exist_ok=True)
    try:
        res = run_p1(args.run_dir)
    except Exception as exc:
        print(f"BLOCKED/ERROR: {exc}")
        return 2

    with open(os.path.join(p1_dir, "p1_cost_baseline.json"), "w", encoding="utf-8") as fp:
        json.dump(res, fp, ensure_ascii=False, indent=2)
    write_p1_md(os.path.join(p1_dir, "p1_cost_baseline.md"), res)
    print(f"PASS: P1 computed {len(res['lines'])} lines (ci_sum={res['ci_sum']:.6f}, mode={res['cost_mode']}).")
    return 0


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
