# -*- coding: utf-8 -*-
"""
VAVE 独立质检只读真源规格与 JSON Schema 校验器 (`qa_independent_specs.py`)。
- 严格零导入任何业务 Skill 脚本 (p0/p1/p2/p3/p4/p5)，切断第三方质检层自审自批耦合 (ISS-QA-01)
- 提供独立 BOM 层级解析、双语 Stage 1 红线判定、评分锚点复核、AIAG-VDA 2019 三轨 AP、
  AST CALC: 求值、同件乘法衰减与零依赖 P2~P5 输入 JSON Schema 校验器
"""

from __future__ import annotations

import ast
import hashlib
import json
import os
import re
from typing import Any, Callable, Dict, List, Optional, Set, Tuple

FINAL_FILE_RE = re.compile(r"^\d{8}_[^\\/:*?\"<>|]+_v\d+\.\d+\.(xlsx|md)$")
SUMMARY_SHEET_NAME = "降本提案汇总（人审页）"
TRACE_SHEET_NAME = "全量过程与证据溯源页"
FINAL_SHEET_NAME = TRACE_SHEET_NAME
LEDGER_SHEET_NAME = TRACE_SHEET_NAME
TRACK_A_MODES = {"COST_L1", "COST_L1_MIXED", "COST_L2"}
QA_FROZEN_WEIGHTS = [0.30, 0.25, 0.20, 0.15, 0.10]
EVIDENCE_RE = re.compile(r"^(INPUT|DICT|SOP|CALC|RESEARCH):.+")
ALLOWED_BC_GRADES = {"QUOTED_VENDOR", "ESTIMATED_ENGINEERING", "ZERO_INVESTMENT"}
BC_QUOTE_SOURCE_RE = re.compile(r"^(QUOTE|INPUT|CONTRACT|RESEARCH):.+")
QA_COST_DICT: Dict[str, Any] = {
    "materials": {
        "HSS-590": (6.20, 2.00, 1),
        "CRS-DC04": (5.60, 2.00, 0),
        "SAPH440": (5.90, 2.00, 1),
        "CRS-SAPH440": (5.90, 2.00, 1),
        "PA66-GF30": (26.00, 0.00, 0),
        "POM-M90": (22.00, 0.00, 0),
        "CuSn6": (78.00, 45.00, 0),
        "EPDM": (24.00, 0.00, 0),
        "SAPH440+POM": (14.50, 0.50, 1),
        "Mild 140/270": (6.30, 2.00, 0),
        "BH 280/400": (6.77, 2.00, 0),
        "HSLA 350/450": (7.78, 2.00, 1),
        "DP 350/600": (8.06, 2.00, 1),
        "DP 500/800": (8.39, 2.00, 1),
        "DP 700/1000": (8.87, 2.00, 1),
        "Cast Iron": (10.15, 2.00, 0),
        "Al-6061": (17.33, 9.50, 0),
        "Al-A356": (18.50, 9.50, 0),
        "Al-ADC12": (18.00, 9.00, 0),
        "Mg-AM60B": (33.71, 14.00, 0),
        "Mg-AZ91D": (33.71, 14.00, 0),
        "PP": (11.50, 0.00, 0),
        "PP-TD20": (13.50, 0.00, 0),
        "ABS": (15.00, 0.00, 0),
        "PC-ABS": (22.50, 0.00, 0),
        "PBT-GF30": (24.00, 0.00, 0),
        "Cu-Wire": (68.00, 48.00, 0),
        "Al-Wire": (24.00, 12.00, 0),
        "PU-Foam": (20.00, 0.00, 0),
        "Glass-Fiber-SMC": (28.00, 0.00, 0),
    },
    "process": {
        "stamping": (0.72, 0.45, 0.03, 0.15, 0.05),
        "injection": (0.95, 0.65, 0.04, 0.00, 0.00),
        "stamping_overmold": (0.78, 0.85, 0.03, 0.15, 0.05),
        "molding": (0.90, 0.70, 0.02, 0.00, 0.00),
        "die_casting": (0.85, 0.70, 0.03, 0.00, 0.00),
        "casting": (0.85, 0.75, 0.03, 0.00, 0.00),
        "machining": (0.65, 0.85, 0.04, 0.10, 0.00),
        "forging": (0.75, 0.80, 0.03, 0.12, 0.04),
        "extrusion": (0.88, 0.50, 0.02, 0.00, 0.00),
        "wire_harness": (0.94, 0.90, 0.02, 0.00, 0.00),
        "electronic_assy": (0.96, 1.10, 0.02, 0.00, 0.00),
        "blow_molding": (0.90, 0.60, 0.02, 0.00, 0.00),
        "foam_molding": (0.92, 0.55, 0.01, 0.00, 0.00),
        "thermoforming": (0.85, 0.55, 0.02, 0.00, 0.00),
    },
    "finish": {
        "电泳": 18.00,
        "电泳黑": 18.00,
        "磷化": 6.00,
        "电镀锌": 22.00,
        "镀锌": 22.00,
        "热镀锌": 20.00,
        "达克罗": 32.00,
        "渗碳发黑": 28.00,
        "局部镀银": 165.00,
        "局部镀锡": 28.00,
        "镀镍": 38.00,
        "阳极氧化": 26.00,
        "喷粉": 16.00,
        "喷漆": 30.00,
        "钝化": 10.00,
        "三防漆": 24.00,
        "激光蚀刻Logo": 35.00,
        "无": 0.00,
    },
    "process_ref_basis": {
        "stamping": (6.00, 0.25),
        "stamping_overmold": (12.00, 0.60),
        "injection": (18.00, 0.40),
        "molding": (20.00, 0.30),
        "die_casting": (18.00, 1.20),
        "casting": (12.00, 1.50),
        "machining": (16.00, 1.80),
        "forging": (10.00, 1.20),
        "extrusion": (18.00, 0.50),
        "wire_harness": (14.00, 2.50),
        "electronic_assy": (22.00, 3.00),
        "blow_molding": (14.00, 0.45),
        "foam_molding": (16.00, 0.40),
        "thermoforming": (14.00, 0.40),
    },
    "coating_context_factors": {
        "STANDALONE_RACK": 1.00,
        "BIW_IMMERSION": 0.25,
    },
    "bop_keywords": [
        ("BUSH-NYLON", 0.55),
        ("PIN-HINGE", 1.50),
        ("ACTUATOR", 22.00),
        ("CLUSTER", 160.00),
        ("SPEAKER", 15.00),
        ("BEARING", 12.00),
        ("CALIPER", 85.00),
        ("WELDNUT", 0.45),
        ("SENSOR", 18.00),
        ("AUDIO", 150.00),
        ("MOTOR", 14.50),
        ("RELAY", 8.50),
        ("VALVE", 16.00),
        ("HARN", 35.00),
        ("CONN", 2.20),
        ("BOLT", 0.95),
        ("BUSH", 1.80),
        ("BUMP", 0.80),
        ("CLIP", 0.35),
        ("FUSE", 28.00),
        ("PUMP", 45.00),
        ("SEAL", 3.20),
        ("SCR", 0.18),
        ("SPR", 0.60),
        ("PIN", 1.50),
        ("BAT", 180.00),
        ("ECU", 120.00),
        ("ECM", 135.00),
        ("OBC", 145.00),
        ("PCB", 32.00),
        ("SW", 2.40),
    ],
}


def qa_verify_baseline_lock(repo_root: str) -> Tuple[str, List[str]]:
    """独立核验 V3 基线资产锁清单 (.agents/skills/vave-qa-gatekeeper/references/baseline_hashes.json) 哈希。"""
    lock_p = os.path.join(repo_root, ".agents", "skills", "vave-qa-gatekeeper", "references", "baseline_hashes.json")
    if not os.path.isfile(lock_p):
        lock_p = os.path.join(repo_root, "outputs", "audit_trail", "baseline_hashes.json")
    if not os.path.isfile(lock_p):
        return "MISSING_LOCK", [f"missing_baseline_hashes_json({lock_p})"]
    with open(lock_p, "r", encoding="utf-8") as fp:
        data = json.load(fp)
    if not isinstance(data, dict) or not data:
        return "CORRUPT_LOCK", ["empty_baseline_hashes_json"]
    mismatches: List[str] = []
    for rel_p, exp_hash in data.items():
        abs_p = rel_p if os.path.isabs(rel_p) else os.path.join(repo_root, rel_p)
        if not os.path.isfile(abs_p):
            mismatches.append(f"missing_baseline_asset:{rel_p}")
            continue
        h = hashlib.sha256()
        with open(abs_p, "rb") as fbin:
            for blk in iter(lambda: fbin.read(65536), b""):
                h.update(blk)
        if h.hexdigest() != str(exp_hash).strip():
            mismatches.append(f"baseline_tampered:{rel_p}")
    return ("LOCKED_VERIFIED" if not mismatches else "LOCK_VIOLATION"), mismatches


QA_BATCH_COATING_FAMILIES = {
    "电泳": "ED",
    "电泳黑": "ED",
    "喷粉": "POWDER",
    "喷漆": "PAINT",
    "磷化": "PHOS",
    "阳极氧化": "ANODIZE",
}


def qa_recompute_p1_from_snapshot(
    snapshot: Dict[str, Any],
    p0: Dict[str, Any],
    p1: Dict[str, Any],
) -> List[str]:
    """从 P0/input_snapshot.json 独立重算 P1 四段式成本(含L1整件涂装去重)与直接报价，验证与 p1_cost_baseline.json 一致性。"""
    errs: List[str] = []
    p1_by_no = {str(x["part_no"]).strip(): x for x in p1.get("lines", [])}
    tg = p0.get("target_group", {})
    l1_node = tg.get("l1", {})
    l1_fin = str(l1_node.get("finish_intent") or "").strip()
    l1_fin_family = QA_BATCH_COATING_FAMILIES.get(l1_fin)
    leaves = tg.get("leaf_parts", [])
    ctx = p0.get("context", {})
    coat_ctx = str(p1.get("coating_context") or ctx.get("coating_context") or "STANDALONE_RACK").strip().upper()
    coat_fac = float(QA_COST_DICT["coating_context_factors"].get(coat_ctx, 1.0))

    for lp in leaves:
        pno = str(lp.get("part_no", "")).strip()
        if pno not in p1_by_no:
            errs.append(f"missing_leaf_in_p1:{pno}")
            continue
        line = p1_by_no[pno]
        qty = float(lp.get("cumulative_qty") or lp.get("qty_per_parent") or 1.0)
        has_dq = (lp.get("unit_cost_cny") is not None and float(lp.get("unit_cost_cny") or 0.0) > 0 and bool(str(lp.get("cost_source", "") or "").strip()))
        if has_dq:
            exp_ext = round(float(lp["unit_cost_cny"]) * qty, 4)
            if abs(float(line.get("est_index") or 0.0) - exp_ext) > max(0.02, 0.01 * exp_ext):
                errs.append(f"dq_est_mismatch:{pno}({line.get('est_index')}!={exp_ext})")
            continue
        if lp.get("make_or_buy") == "外购BOP":
            up_no = pno.upper()
            hit_p = next((pr for kw, pr in QA_COST_DICT["bop_keywords"] if kw in up_no), None)
            if hit_p is None:
                errs.append(f"bop_dict_miss:{pno}")
            else:
                exp_bop = round(hit_p * qty, 4)
                if abs(float(line.get("bop_or_assy") or 0.0) - exp_bop) > 0.05:
                    errs.append(f"bop_cost_mismatch:{pno}({line.get('bop_or_assy')}!={exp_bop})")
            continue
        mg = str(lp.get("material_grade", "")).strip()
        pf = str(lp.get("process_family", "")).strip()
        fi = str(lp.get("finish_intent", "")).strip()
        if mg not in QA_COST_DICT["materials"] or pf not in QA_COST_DICT["process"] or fi not in QA_COST_DICT["finish"]:
            errs.append(f"dict_miss:{pno}({mg}/{pf}/{fi})")
            continue
        p_mat, p_scrap, is_hss = QA_COST_DICT["materials"][mg]
        eta, k_base, k_hole, k_hss, k_thick = QA_COST_DICT["process"][pf]
        ref_r, base_fee = QA_COST_DICT["process_ref_basis"][pf]
        net_wt = float(lp.get("unit_net_wt_kg") or 0.0) * qty
        gross_wt = net_wt / eta
        exp_mat = round(gross_wt * p_mat - (gross_wt - net_wt) * p_scrap, 6)
        holes = float(lp.get("hole_count") or 0.0)
        thick = float(lp.get("thickness_mm") or 0.0)
        holes_eff = min(holes, 10.0) + max(0.0, min(holes - 10.0, 20.0)) * 0.4 + max(0.0, holes - 30.0) * 0.1
        k_dyn = k_base + min(0.45, k_hole * holes_eff) + (k_hss if is_hss else 0.0) + (k_thick if thick > 1.5 else 0.0)
        exp_proc = (gross_wt * ref_r * k_dyn) + (qty * base_fee)
        if lp.get("tooling_cost_cny") and float(lp["tooling_cost_cny"]) > 0:
            q_vol = float(ctx.get("annual_volume_q") or 0.0)
            life_l = float(ctx.get("remaining_life_l") or 0.0)
            if q_vol > 0 and life_l > 0:
                exp_proc += float(lp["tooling_cost_cny"]) / (q_vol * life_l)
        fin_fam = QA_BATCH_COATING_FAMILIES.get(fi)
        if fi != "无" and l1_fin_family is not None and fin_fam == l1_fin_family:
            exp_fin = 0.0
        else:
            exp_fin = round((float(lp.get("surface_area_m2") or 0.0) * qty) * QA_COST_DICT["finish"][fi], 6)
        if abs(float(line.get("mat_cost") or 0.0) - exp_mat) > max(0.05, 0.01 * max(exp_mat, 1.0)):
            errs.append(f"mat_recompute_mismatch:{pno}({line.get('mat_cost')}!={exp_mat:.4f})")
        if abs(float(line.get("proc_cost") or 0.0) - exp_proc) > max(0.05, 0.01 * max(exp_proc, 1.0)):
            errs.append(f"proc_recompute_mismatch:{pno}({line.get('proc_cost')}!={exp_proc:.4f})")
        if abs(float(line.get("finish_cost") or 0.0) - exp_fin) > max(0.05, 0.01 * max(exp_fin, 1.0)):
            errs.append(f"fin_recompute_mismatch:{pno}({line.get('finish_cost')}!={exp_fin:.4f})")
    return errs

SUMMARY_EXPECTED_HEADERS: List[str] = [
    "提案包编号",
    "对应组件/子总成名称",
    "对应零部件名称",
    "降本方案核心内容",
    "预估降本幅度(%)",
    "预计单车降本(CNY)",
    "预估B+C投入(CNY)",
    "预计实施周期(月)",
    "主要工程风险与落地必做验证",
    "伴随增本与对冲说明",
    "专家评审意见",
    "备注",
]
SUMMARY_FORBIDDEN_HEADERS: Set[str] = {
    "创意编号",
    "idea_id",
    "纳入入围创意",
    "创意数",
    "组合选择状态",
    "入围状态",
    "降本(30%)",
    "风控(25%)",
    "投资(20%)",
    "周期(15%)",
    "DFMA(10%)",
    "加权总分",
    "相对基准Δ",
    "组件层级路径",
    "关联fmea_id",
    "S/O/D",
    "基线RPN",
    "门禁等级",
    "证据来源",
    "激活诚实黄签",
    "yellow_signs",
    "互斥组",
}

ALLOWED_OPT_LEVELS = {"L1系统架构级", "L2跨组件架构级", "L3穿透单件级", "Ln底层单件级"}
ALLOWED_SOURCE_CHANNELS = {"LV-A", "LV-B", "ELIM", "H*", "HARMFUL", "MONITOR", "PROTECT"}
ALLOWED_PROTECT_ACTIONS = {"yield_nesting", "process_efficiency", "non_load_topology"}

P3_REASONING_REQUIRED_KEYS: Dict[str, Set[str]] = {
    "P3-1": {
        "reasoning_id",
        "target_fn_id",
        "governing_physics_equation",
        "challenged_legacy_assumption",
        "theoretical_minimum_limit",
    },
    "P3-2": {
        "reasoning_id",
        "triz_tool",
        "target_or_harmful_node",
        "trimmed_part_and_new_carrier_or_improving_worsening_params",
        "inventive_principle_no_and_name",
    },
    "P3-3": {
        "reasoning_id",
        "dimension",
        "baseline_spec",
        "benchmark_a_spec",
        "benchmark_route_action",
        "teardown_verified",
    },
    "P3-4": {
        "reasoning_id",
        "scan_part_no",
        "q1_motion",
        "q2_diff_material",
        "q3_service",
        "q4_reg_boundary",
        "ecrs_action",
        "rationale",
    },
    "P3-5": {
        "reasoning_id",
        "current_spec",
        "candidate_spec",
        "dict_rate_delta",
        "boundary_limits",
        "mandatory_dv_pv_gate",
    },
}

_PART_CALL_RE = re.compile(
    r"\b(CI|MAT_CI|PROC_CI|FINISH_CI|BOP_CI|MAT_RATIO|PROC_RATIO|FINISH_RATIO)\s*\(\s*([^()\"']+?)\s*\)"
)
_PCT_RE = re.compile(r"(?<![A-Za-z0-9_])(\d+(?:\.\d+)?)\s*%")


def qa_official_aiag_vda_ap(s_val: int, o_val: int, d_val: int) -> str:
    """独立 AIAG-VDA 2019 DFMEA 官方 Action Priority (H/M/L) 查表，零 RPN 混同。"""
    if s_val >= 9:
        if o_val >= 6:
            return "H"
        if o_val >= 4:
            return "H" if d_val >= 2 else "M"
        if o_val >= 2:
            if d_val >= 5:
                return "H"
            return "M" if d_val >= 2 else "L"
        return "L"
    if s_val >= 7:
        if o_val >= 8:
            return "H"
        if o_val >= 6:
            return "H" if d_val >= 2 else "M"
        if o_val >= 4:
            return "H" if d_val >= 7 else "M"
        if o_val >= 2:
            return "M" if d_val >= 5 else "L"
        return "L"
    if s_val >= 5:
        if o_val >= 8:
            return "H" if d_val >= 5 else "M"
        if o_val >= 6:
            if d_val >= 7:
                return "H"
            return "M" if d_val >= 2 else "L"
        if o_val >= 4:
            return "M" if d_val >= 7 else "L"
        return "L"
    if s_val >= 2:
        if o_val >= 8 and d_val >= 5:
            return "M"
        return "L"
    return "L"


def qa_safety_policy_gate(s_val: int, o_val: int) -> str:
    """企标安全加严门禁轨：高致命后果 (S>=9 且 O>=2) 强制亮灯强控。"""
    return "SAFETY-HOLD(企标强控:S>=9&O>=2)" if (s_val >= 9 and o_val >= 2) else "—"


def qa_extract_why_min_s(why_chain: str) -> Optional[int]:
    """从 P2d / FMEA Why 失效链中提取 S=<num> 严重度下限。"""
    nums = [int(m) for m in re.findall(r"S\s*=\s*(\d+)", str(why_chain or ""), re.I)]
    return max(nums) if nums else None


def qa_format_component_paths_cell(paths: List[str]) -> str:
    if len(paths) == 1:
        return paths[0]
    return "\n".join(f"{idx}) {p}" for idx, p in enumerate(paths, start=1))


def qa_build_bom_hierarchy_resolver(
    snapshot: Dict[str, Any],
    p1: Dict[str, Any],
) -> Callable[[str], str]:
    """从 P0/input_snapshot.json 与 P1/p1_cost_baseline.json 独立递归解析 L1→...→Ln BOM 层级路径。"""
    bom_rows = snapshot.get("bom_rows", [])
    bom_by_no: Dict[str, Dict[str, Any]] = {
        str(r["part_no"]).strip(): r for r in bom_rows if str(r.get("part_no", "")).strip()
    }
    p1_by_no: Dict[str, Dict[str, Any]] = {
        str(r["part_no"]).strip(): r for r in p1.get("lines", []) if str(r.get("part_no", "")).strip()
    }
    assy_no = str(p1.get("assembly_part_no", "")).strip()
    memo: Dict[str, str] = {}

    def resolve(part_no: str) -> str:
        key = str(part_no or "").strip()
        if key in memo:
            return memo[key]

        if key in bom_by_no:
            chain: List[Dict[str, Any]] = []
            cur = key
            visited: Set[str] = set()
            while cur in bom_by_no and cur not in visited:
                visited.add(cur)
                node = bom_by_no[cur]
                chain.append(node)
                parent = str(node.get("parent_part_no", "")).strip()
                if node.get("bom_level") == 1 or parent in ("", "—", "-") or parent not in bom_by_no:
                    break
                cur = parent
            chain.reverse()
            formatted = " → ".join(
                f"L{n['bom_level']}:{n['part_no']}({n['part_name']})" for n in chain
            )
            memo[key] = formatted
            return formatted

        if key in p1_by_no:
            p1_line = p1_by_no[key]
            l2_sub = str(p1_line.get("l2_sub_id", "")).strip()
            parent_bom_no: Optional[str] = None
            if l2_sub in bom_by_no:
                parent_bom_no = l2_sub
            elif assy_no in bom_by_no:
                parent_bom_no = assy_no
            if parent_bom_no is None:
                raise ValueError(f"无法溯源 P1 工序行 {key} 的上级 BOM 节点")
            parent_path = resolve(parent_bom_no)
            formatted = f"{parent_path} → [{p1_line['category']}]{p1_line['part_no']}({p1_line['part_name']})"
            memo[key] = formatted
            return formatted

        raise ValueError(f"无法溯源BOM组件层级: 件号 {key} 既不在 input_snapshot.json 也不在 p1_cost_baseline.json")

    return resolve


def qa_evaluate_stage1_redline(
    idea: Dict[str, Any],
    safety_parts: Set[str],
    context_redlines: str,
) -> Tuple[str, str]:
    """独立中英双语 + 结构化布尔 Stage 1 安全/法规/冻结硬点红线检查器。"""
    if idea.get("stage1_override") == "REJECT":
        return "REJECT", idea.get("stage1_override_reason") or "命中显式安全/法规硬红线拦截(R-EXP-01)"

    desc = " ".join([
        str(idea.get("summary", "")),
        str(idea.get("description", "")),
        str(idea.get("risk_and_validation", "")),
    ])
    t_parts = set(idea.get("target_part_nos", []))

    hits_safety_part = bool(t_parts & safety_parts) or bool(idea.get("involves_safety_part", False))
    explicit_unsafe_thin = bool(
        re.search(
            r"(无补偿|不增加强筋|直接将.*减薄|直接减薄|削弱主断面|削弱绝缘|"
            r"without\s+(?:rib|reinforcement|compensation|stiffener)|uncompensated\s+(?:thin|reduc|down-?gaug)|"
            r"weaken\s+(?:main\s+)?(?:cross-?section|load\s*path|section|insulation))",
            desc,
            re.I,
        )
    )
    thinning_hit = bool(
        re.search(
            r"(减薄|削弱主断面|降低壁厚|降厚|缩减线径且未等电导补偿|"
            r"(?:direct(?:ly)?\s+)?(?:reduce|thin(?:ning)?|down-?gauge|decrease)\s+(?:[\w\-]+\s+){0,3}(?:wall\s+)?(?:thickness|gauge|cross-?section|section|bracket)|"
            r"remove\s+(?:reinforc\w*\s+)?rib|weaken\s+(?:[\w\-]+\s+){0,2}(?:cross-?section|load\s*path|section))",
            desc,
            re.I,
        )
    )
    non_load_only = bool(re.search(r"(非受力|non-?load)", desc, re.I)) and not explicit_unsafe_thin
    has_comp = bool(
        re.search(
            r"(补强|加强筋|等效截面补偿|等刚度|闭口翻边|等电导补偿|"
            r"(?:add|with)\s+(?:[\w\-]+\s+){0,2}(?:rib|reinforcement|stiffener|flange)|"
            r"equivalent\s+stiffness|closed\s+section|box\s+section)",
            desc,
            re.I,
        )
    ) and not explicit_unsafe_thin
    cae_or_proof = bool(
        idea.get("structural_equivalence_proof")
        or re.search(
            r"(CAE|FEA|仿真|刚度校核|疲劳校核|台架验证|结构校核|等效截面计算|stiffness\s+match|fe\s+analysis)",
            desc,
            re.I,
        )
    )
    if idea.get("uncompensated_safety_thinning") is True or (
        hits_safety_part and (explicit_unsafe_thin or (thinning_hit and not non_load_only and not (has_comp and cae_or_proof)))
    ):
        return "REJECT", f"违反安全法规件零无补偿削弱红线(R-SAF-01): {sorted(t_parts & safety_parts)}"

    dyn_bolt_pats = re.findall(r"\d+\s*[×x*]\s*M\d+", context_redlines or "", re.I)
    dyn_bolt_hit = any(
        re.search(rf"(?:取消|移动|变更|更改|调整|remove|relocate|modify).{{0,16}}{re.escape(bp)}", desc, re.I)
        for bp in dyn_bolt_pats
    )
    if (
        idea.get("frozen_hardpoint_violation") is True
        or idea.get("envelope_interference") is True
        or dyn_bolt_hit
        or re.search(
            r"(取消|移动|变更|取消原|偏移|更改).*(冻结硬点|车身硬点|安装硬点|定位硬点|运动硬点|安全锚点|接口定义|硬点)",
            desc,
        )
        or re.search(r"(包络超界|机械运动干涉|突破冻结边界)", desc)
        or re.search(
            r"(?:move|relocate|shift|alter|change|remove|delete|modify)\s+(?:the\s+)?(?:[\w\-]+\s+){0,4}"
            r"(?:frozen\s+)?(?:hard-?point|mounting\s+point|bolt\s+pattern|anchor\s+point|frozen\s+interface|datum|kinematic\s+point|biw\s+interface)",
            desc,
            re.I,
        )
        or re.search(
            r"(?:envelope\s+(?:violation|breach|exceed)|kinematic\s+interference|packaging\s+clash)",
            desc,
            re.I,
        )
    ):
        return "REJECT", f"违反项目冻结硬点与包络边界(R-HPT-01): {context_redlines}"

    if (
        idea.get("regulation_violation") is True
        or re.search(
            r"(取消IP65|取消IP67|取消IP6K9K|放弃碰撞|跳过强制国标|跳过安全法规|跳过ECE|跳过FMVSS|违反FMVSS|违反IIHS|违反ISO\s*26262|跳过EMC|违反EMC|取消EMC屏蔽|违反UL\s*94|取消阻燃|降低绝缘耐压|引发热失控|取消主散热|取消接地|取消主防腐|取消安全锚点)",
            desc,
            re.I,
        )
        or re.search(
            r"(?:skip|waive|bypass|violate|omit|remove|cancel|drop|downgrade)\s+(?:[\w\-]+\s+){0,3}"
            r"(?:FMVSS|ECE|ISO\s*26262|IIHS|NCAP|IP65|IP67|IP6K9K|UL\s*94|EMC|CISPR|crash\s+test|flame\s+retard\w*|insulation|grounding|thermal\s+runaway|corrosion\s+protection|e-?coat)",
            desc,
            re.I,
        )
    ):
        return "REJECT", f"违反强制法规与质量底线(R-REG-01): {context_redlines}"

    for std_code in re.findall(r"(?:GB/T|GB|ECE|FMVSS|ISO|CISPR|UL|SAE|QC/T)\s*[A-Z0-9\-]*\d+", context_redlines or "", re.I):
        compact = re.sub(r"\s+", r"\\s*", re.escape(std_code.strip()))
        if re.search(rf"(?:跳过|违反|取消|放弃|skip|waive|bypass|violate|omit|remove|cancel|drop)\s*{compact}", desc, re.I):
            return "REJECT", f"违反上下文卡指定强制标准({std_code}): {context_redlines}"

    return "PASS", "—"


def qa_expected_cost_score_band(saving_pct: float) -> int:
    if saving_pct < 0.01:
        return 1
    if saving_pct < 0.02:
        return 2
    if saving_pct < 0.035:
        return 3
    if saving_pct < 0.05:
        return 4
    return 5


def qa_expected_investment_score_band(
    b_cny: float,
    c_cny: float,
    saving_pct: float,
    cost_mode: str,
    baseline_unit_cost_cny: Optional[float],
    annual_volume_q: float,
    max_payback_months: float,
) -> Optional[int]:
    bc = float(b_cny) + float(c_cny)
    if bc <= 1e-6:
        return 5
    if cost_mode in TRACK_A_MODES and baseline_unit_cost_cny is not None and annual_volume_q > 0:
        ann_sav = float(baseline_unit_cost_cny) * max(float(saving_pct), 0.0) * float(annual_volume_q)
        if ann_sav <= 1e-6:
            return 1
        pb_m = bc / (ann_sav / 12.0)
        ref_pb = max(float(max_payback_months or 12.0), 12.0)
        if pb_m <= min(6.0, 0.35 * ref_pb):
            return 5
        if pb_m <= min(12.0, 0.65 * ref_pb):
            return 4
        if pb_m <= ref_pb:
            return 3
        if pb_m <= 1.5 * ref_pb:
            return 2
        return 1
    return None


def qa_expected_leadtime_score_band(lt_months: float) -> int:
    if lt_months <= 1.5:
        return 5
    if lt_months <= 3.0:
        return 4
    if lt_months <= 6.0:
        return 3
    if lt_months <= 9.0:
        return 2
    return 1


def qa_validate_scoring_anchors(
    row: Dict[str, Any],
    idea: Dict[str, Any],
    matched_fmeas: List[Dict[str, Any]],
    cost_mode: str = "COST_L3",
    baseline_unit_cost_cny: Optional[float] = None,
    annual_volume_q: float = 0.0,
    max_payback_months: float = 12.0,
) -> None:
    """独立核验全 5 维收紧版客观评分锚点一致性。"""
    iid = row["idea_id"]
    scores = [int(s) for s in row["scores"]]
    sav = float(idea.get("estimated_saving_pct", 0.0) or 0.0)
    exp_cost = qa_expected_cost_score_band(sav)
    if (sav <= 0.0 and scores[0] >= 4) or abs(scores[0] - exp_cost) > 1:
        raise ValueError(
            f"SCORE_ANCHOR_VIOLATION: {iid} 降本得分={scores[0]} 与 P3 降幅 {sav*100:.2f}% (参考档={exp_cost}) 偏差超 ±1"
        )

    high_unverified = [
        fm["fmea_id"]
        for fm in matched_fmeas
        if (
            int(fm.get("S", 0)) >= 9
            or fm.get("ap_level") == "H"
            or fm.get("effective_gate_level") == "H"
        )
        and "YS_NO_TEST_TRUTH" in str(fm.get("yellow_sign", ""))
    ]
    if high_unverified and scores[1] >= 4:
        raise ValueError(
            f"SCORE_ANCHOR_VIOLATION: {iid} 关联未实测高危 FMEA {high_unverified}，风控维度严禁打 {scores[1]}/5 (上限3/5)"
        )

    b_cny = float(row.get("tooling_b_cny") or idea.get("tooling_b_cny") or 0.0)
    c_cny = float(row.get("validation_c_cny") or idea.get("validation_c_cny") or 0.0)
    exp_inv = qa_expected_investment_score_band(
        b_cny, c_cny, sav, cost_mode, baseline_unit_cost_cny, annual_volume_q, max_payback_months
    )
    if exp_inv is not None and abs(scores[2] - exp_inv) > 1:
        raise ValueError(
            f"SCORE_ANCHOR_VIOLATION: {iid} 投资得分={scores[2]} 与参考档={exp_inv} 偏差超 ±1"
        )
    if exp_inv is None and (b_cny + c_cny) >= 500000 and scores[2] >= 5:
        raise ValueError(f"SCORE_ANCHOR_VIOLATION: {iid} 高额未定单价B+C={b_cny+c_cny:,.0f} 禁打 5/5")

    lt_raw = idea.get("lead_time_months")
    if lt_raw is not None:
        exp_lt = qa_expected_leadtime_score_band(float(lt_raw))
        if abs(scores[3] - exp_lt) > 1:
            raise ValueError(
                f"SCORE_ANCHOR_VIOLATION: {iid} 周期得分={scores[3]} 与 {float(lt_raw):.1f}月 (参考档={exp_lt}) 偏差超 ±1"
            )

    desc_txt = f"{row.get('summary', '')} {idea.get('description', '')}"
    if (
        re.search(r"(?:新增|增加)(?:[\w\-]*)(?:工序|步骤|零件|紧固件|热处理|工装步骤)", desc_txt)
        and not re.search(r"(?:合并|消除|取消|减少零件|一体化|少件化)", desc_txt)
        and scores[4] >= 5
    ):
        raise ValueError(f"SCORE_ANCHOR_VIOLATION: {iid} 新增工序/零件却无少件合并，DFMA严禁打5/5")


def qa_compute_cum_qty_map(snapshot: Dict[str, Any], assy_no: str) -> Dict[str, float]:
    """从 P0/input_snapshot.json 独立计算父链用量累乘。"""
    bom_rows = snapshot.get("bom_rows", [])
    by_no = {str(r.get("part_no", "")).strip(): r for r in bom_rows if str(r.get("part_no", "")).strip()}
    out: Dict[str, float] = {}
    for pn in by_no:
        cur = pn
        seen: Set[str] = set()
        cum = 1.0
        root_hit = None
        while cur in by_no and cur not in seen:
            seen.add(cur)
            node = by_no[cur]
            cum *= float(node.get("qty_per_parent") or 1.0)
            if int(node.get("bom_level") or 0) == 1:
                root_hit = cur
                break
            cur = str(node.get("parent_part_no", "") or "").strip()
        if root_hit == assy_no:
            out[pn] = round(cum, 6)
    return out


def qa_subtree_lines(tp: str, p1: Dict[str, Any], snapshot: Dict[str, Any]) -> List[Dict[str, Any]]:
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


def _qa_strip_trailing_note(expr: str) -> str:
    s = expr.strip()
    func_tail_re = re.compile(
        r"\b(?:CI|MAT_CI|PROC_CI|FINISH_CI|BOP_CI|MAT_RATIO|PROC_RATIO|FINISH_RATIO|COST_DELTA|SUM|MIN|MAX)\s*$"
    )
    while s.endswith(")"):
        depth = 0
        open_idx = -1
        for i in range(len(s) - 1, -1, -1):
            if s[i] == ")":
                depth += 1
            elif s[i] == "(":
                depth -= 1
                if depth == 0:
                    open_idx = i
                    break
        if open_idx <= 0:
            break
        prefix = s[:open_idx].rstrip()
        if not prefix or prefix[-1] in "+-*/(," or func_tail_re.search(prefix):
            break
        inner = s[open_idx + 1 : -1]
        if re.search(r"[\u4e00-\u9fff]|NHTSA|Fig|Sec|p\.\d|DOT_HS|ref|仅|按|参考", inner, re.I):
            s = prefix
        else:
            break
    return s.strip()


def _qa_split_top_eq(expr: str) -> Tuple[str, Optional[str]]:
    depth = 0
    for i, ch in enumerate(expr):
        if ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
        elif ch == "=" and depth == 0:
            return expr[:i].strip(), expr[i + 1 :].strip()
    return expr.strip(), None


def _qa_eval_ast(node: ast.AST, funcs: Dict[str, Any]) -> float:
    if isinstance(node, ast.Expression):
        return _qa_eval_ast(node.body, funcs)
    if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
        return float(node.value)
    if isinstance(node, ast.UnaryOp):
        v = _qa_eval_ast(node.operand, funcs)
        if isinstance(node.op, ast.UAdd):
            return +v
        if isinstance(node.op, ast.USub):
            return -v
        raise ValueError("unsupported unary")
    if isinstance(node, ast.BinOp):
        lv = _qa_eval_ast(node.left, funcs)
        rv = _qa_eval_ast(node.right, funcs)
        if isinstance(node.op, ast.Add):
            return lv + rv
        if isinstance(node.op, ast.Sub):
            return lv - rv
        if isinstance(node.op, ast.Mult):
            return lv * rv
        if isinstance(node.op, ast.Div):
            if abs(rv) < 1e-12:
                raise ValueError("zero division")
            return lv / rv
        raise ValueError("unsupported op")
    if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id in funcs and not node.keywords:
        args: List[Any] = []
        for a in node.args:
            if isinstance(a, ast.Constant) and isinstance(a.value, str):
                args.append(a.value)
            else:
                args.append(_qa_eval_ast(a, funcs))
        return float(funcs[node.func.id](*args))
    raise ValueError(f"forbidden ast: {ast.dump(node)}")


def qa_verify_calc(
    derivation: str,
    p1: Dict[str, Any],
    snapshot: Dict[str, Any],
    target_part_nos: List[str],
) -> Tuple[float, float]:
    raw = str(derivation or "").strip()
    if not raw.upper().startswith("CALC:"):
        raise ValueError("missing CALC:")
    body = _qa_strip_trailing_note(raw[5:].strip())
    lhs_raw, _ = _qa_split_top_eq(body)
    p1_lines = p1.get("lines", [])
    by_no = {x["part_no"]: x for x in p1_lines}
    est_sum = float(p1.get("est_index_sum") or 0.0) or 1.0

    def resolve(tok: str) -> Dict[str, Any]:
        tok = tok.strip()
        if tok in by_no:
            return by_no[tok]
        if tok in p1.get("l2_summary", {}):
            sub_l = qa_subtree_lines(tok, p1, snapshot)
            return {
                "ci_share": float(p1["l2_summary"][tok]),
                "est_index": sum(x["est_index"] for x in sub_l) or (float(p1["l2_summary"][tok]) * est_sum),
                "mat_cost": sum(x["mat_cost"] for x in sub_l),
                "proc_cost": sum(x["proc_cost"] for x in sub_l),
                "finish_cost": sum(x["finish_cost"] for x in sub_l),
                "bop_or_assy": sum(x["bop_or_assy"] for x in sub_l),
            }
        sub_l = qa_subtree_lines(tok, p1, snapshot)
        if sub_l and any(r.get("part_no") == tok for r in snapshot.get("bom_rows", [])):
            return {
                "ci_share": sum(x["ci_share"] for x in sub_l),
                "est_index": sum(x["est_index"] for x in sub_l),
                "mat_cost": sum(x["mat_cost"] for x in sub_l),
                "proc_cost": sum(x["proc_cost"] for x in sub_l),
                "finish_cost": sum(x["finish_cost"] for x in sub_l),
                "bop_or_assy": sum(x["bop_or_assy"] for x in sub_l),
            }
        raise ValueError(f"unknown exact part {tok}")

    def fn_ci(tok: str, inline_v: Optional[float] = None) -> float:
        act = float(resolve(tok)["ci_share"])
        if inline_v is not None and abs(act - float(inline_v)) > 0.0005:
            raise ValueError(f"inline CI mismatch {tok}")
        return act

    funcs = {
        "CI": fn_ci,
        "MAT_CI": lambda t: float(resolve(t).get("mat_cost", 0.0)) / est_sum,
        "PROC_CI": lambda t: float(resolve(t).get("proc_cost", 0.0)) / est_sum,
        "FINISH_CI": lambda t: float(resolve(t).get("finish_cost", 0.0)) / est_sum,
        "BOP_CI": lambda t: float(resolve(t).get("bop_or_assy", 0.0)) / est_sum,
        "MAT_RATIO": lambda t: float(resolve(t).get("mat_cost", 0.0)) / max(float(resolve(t).get("est_index", 0.0)), 1e-12),
        "PROC_RATIO": lambda t: float(resolve(t).get("proc_cost", 0.0)) / max(float(resolve(t).get("est_index", 0.0)), 1e-12),
        "FINISH_RATIO": lambda t: float(resolve(t).get("finish_cost", 0.0)) / max(float(resolve(t).get("est_index", 0.0)), 1e-12),
        "COST_DELTA": lambda o, n, b: (float(o) - float(n)) / float(b),
        "SUM": lambda *vals: sum(float(v) for v in vals),
        "MIN": lambda *vals: min(float(v) for v in vals),
        "MAX": lambda *vals: max(float(v) for v in vals),
    }

    def _repl(m: re.Match) -> str:
        arg_raw = m.group(2).strip()
        if "=" in arg_raw:
            p_tok, v_tok = arg_raw.split("=", 1)
            v_num = float(v_tok.strip().rstrip("%")) / (100.0 if "%" in v_tok else 1.0)
            return f"{m.group(1)}({json.dumps(p_tok.strip())}, {v_num})"
        return f"{m.group(1)}({json.dumps(arg_raw)})"

    prep = _PCT_RE.sub(r"(\1/100.0)", _PART_CALL_RE.sub(_repl, lhs_raw))
    calc_val = _qa_eval_ast(ast.parse(prep, mode="eval"), funcs)
    cap_lines = {ln["part_no"]: float(ln["ci_share"]) for tp in target_part_nos for ln in qa_subtree_lines(tp, p1, snapshot)}
    return calc_val, sum(cap_lines.values())


def qa_normalize_mutex_cluster_key(idea: Dict[str, Any]) -> str:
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


_QA_PART_DERIV_RE = re.compile(
    r"\b(CI|MAT_CI|PROC_CI|FINISH_CI|BOP_CI|MAT_RATIO|PROC_RATIO|FINISH_RATIO)\s*\(\s*([^()\"'=]+?)(?:=[^()]*)?\s*\)"
)


def _qa_allocate_saving_by_part(
    idea: Dict[str, Any],
    sub_lines: Dict[str, float],
    p1: Dict[str, Any],
    snapshot: Dict[str, Any],
) -> Dict[str, float]:
    sav = float(idea.get("estimated_saving_pct", 0.0) or 0.0)
    cap_ci = sum(sub_lines.values())
    if cap_ci <= 1e-12 or not sub_lines:
        return {}
    if len(sub_lines) == 1:
        only_p = next(iter(sub_lines))
        return {only_p: min(1.0, sav / cap_ci)}
    deriv = str(idea.get("saving_derivation", "") or "").strip()
    tokens = [m.group(2).strip() for m in _QA_PART_DERIV_RE.finditer(deriv)]
    if len(set(tokens)) >= 2:
        part_weights: Dict[str, float] = {}
        for m in _QA_PART_DERIV_RE.finditer(deriv):
            tok = m.group(2).strip()
            tok_lines = qa_subtree_lines(tok, p1, snapshot)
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


def qa_compute_multiplicative_savings(
    ideas: List[Dict[str, Any]],
    p1: Dict[str, Any],
    snapshot: Dict[str, Any],
) -> Tuple[float, float, List[Dict[str, Any]]]:
    """独立实现按 CALC 分件归因 + 同互斥族聚类去重 + 乘法衰减 1 - Π(1 - r_k)。"""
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
        sub_lines: Dict[str, float] = {}
        for tp in it.get("target_part_nos", []):
            for ln in qa_subtree_lines(tp, p1, snapshot):
                sub_lines[ln["part_no"]] = float(ln["ci_share"])
        per_part_ratios = _qa_allocate_saving_by_part(it, sub_lines, p1, snapshot)
        if not per_part_ratios:
            continue
        ckey = qa_normalize_mutex_cluster_key(it)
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
            "ci_part": round(ci_p, 8),
            "net_part_saving_pct": round(net_part, 6),
            "net_assembly_saving_pct": round(net_assy, 6),
        })

    return round(net_total, 6), round(raw_linear, 6), breakdown


def validate_phase_input_schema(phase: str, payload: Any, run_dir: Optional[str] = None) -> List[str]:
    """
    零第三方依赖确定性输入 JSON Schema + 联动前置语义校验器 (覆盖 P2 / P3 / P4 / P5)。
    若提供 run_dir，将进一步联动核验上游 P1/P2 契约（ORG-01 / RULE-2 / 最小独立簇数）。
    返回可读错误列表；返回 [] 表示 100% 符合输入契约。
    """
    errs: List[str] = []
    ph = str(phase or "").strip().upper()
    if not isinstance(payload, dict):
        return [f"[{ph}] 顶层 JSON 必须为对象(dict)，实得 {type(payload).__name__}"]

    def _safe_load_run_json(rel_p: str) -> Optional[Dict[str, Any]]:
        if not run_dir:
            return None
        fp = os.path.join(run_dir, rel_p)
        if not os.path.isfile(fp):
            return None
        try:
            with open(fp, "r", encoding="utf-8") as handle:
                obj = json.load(handle)
                return obj if isinstance(obj, dict) else None
        except Exception:
            return None

    if ph == "P2":
        for sec in ("p2a", "p2b", "p2c", "p2d"):
            if not isinstance(payload.get(sec), dict):
                errs.append(f"[P2] 缺少顶层对象字段 '{sec}'")
        if errs:
            return errs

        p2a_fns = payload["p2a"].get("functions")
        elim_ids: Set[str] = set()
        if not isinstance(p2a_fns, list) or not p2a_fns:
            errs.append("[P2.p2a] 'functions' 必须为非空列表")
        else:
            p1_doc = _safe_load_run_json(os.path.join("P1", "p1_cost_baseline.json"))
            p1_safety = {
                str(ln.get("part_no", "")).strip()
                for ln in (p1_doc.get("lines", []) if p1_doc else [])
                if str(ln.get("safety_reg_flag", "")).upper() == "Y"
            }
            for i, fn in enumerate(p2a_fns):
                if not isinstance(fn, dict):
                    errs.append(f"[P2.p2a] functions[{i}] 必须为 dict")
                    continue
                for rk in ("fn_id", "fn_name", "safety_reg_flag", "test1", "test2", "test3"):
                    if not str(fn.get(rk, "") or "").strip():
                        errs.append(f"[P2.p2a] functions[{i}] 缺少必填字段 '{rk}'")
                if not isinstance(fn.get("carrier_part_nos"), list) or not fn["carrier_part_nos"]:
                    errs.append(f"[P2.p2a] functions[{i}].carrier_part_nos 必须为非空列表")
                is_elim = (
                    not bool(fn.get("is_high_level"))
                    and not bool(fn.get("is_harmful"))
                    and str(fn.get("test2", "")).upper() == "N"
                )
                if is_elim:
                    fid = str(fn.get("fn_id", "")).strip()
                    if fid:
                        elim_ids.add(fid)
                    wp = str(fn.get("why_parent", "") or "").strip()
                    if wp not in ("—", "-", ""):
                        errs.append(f"[P2.p2a] ELIM 冗余功能 {fid or i} 的 why_parent 必须为 '—' (实得 {wp!r})")
                if p1_safety:
                    carried = {str(x).strip() for x in (fn.get("carrier_part_nos") or [])}
                    if (carried & p1_safety) and str(fn.get("safety_reg_flag", "")).upper() != "Y":
                        errs.append(
                            f"[P2.p2a] ORG-01: {fn.get('fn_id')} 承载 P1 安全件 {sorted(carried & p1_safety)}，safety_reg_flag 必须为 'Y'"
                        )

        exps = payload["p2b"].get("experts")
        if not isinstance(exps, list) or len(exps) < 3:
            errs.append("[P2.p2b] 'experts' 必须为不少于 3 席专家的列表")
        else:
            for i, ex in enumerate(exps):
                if not isinstance(ex, dict) or not str(ex.get("role", "") or "").strip():
                    errs.append(f"[P2.p2b] experts[{i}] 缺少 'role'")
                    continue
                mat = ex.get("upper_triangle")
                if not isinstance(mat, list) or not mat or not all(isinstance(r, list) and len(r) == len(mat) for r in mat):
                    errs.append(f"[P2.p2b] experts[{i}].upper_triangle 必须为非空 N×N 方阵")
                r1_mat = ex.get("round1_upper_triangle")
                if not isinstance(r1_mat, list) or not r1_mat or not all(isinstance(r, list) and len(r) == len(r1_mat) for r in r1_mat):
                    errs.append(f"[P2.p2b] experts[{i}].round1_upper_triangle 必须为非空 N×N 初始矩阵")

        allocs = payload["p2c"].get("allocations")
        if not isinstance(allocs, list) or not allocs:
            errs.append("[P2.p2c] 'allocations' 必须为非空列表")
        else:
            p1_doc = _safe_load_run_json(os.path.join("P1", "p1_cost_baseline.json"))
            p1_rule2_req = {
                str(ln.get("part_no", "")).strip()
                for ln in (p1_doc.get("lines", []) if p1_doc else [])
                if float(ln.get("finish_cost") or 0.0) > 0 and float(ln.get("mat_cost") or 0.0) > 0
            }
            for i, al in enumerate(allocs):
                if not isinstance(al, dict) or not str(al.get("part_no", "") or "").strip() or not str(al.get("rule", "") or "").strip():
                    errs.append(f"[P2.p2c] allocations[{i}] 必须含非空 'part_no' 与 'rule'")
                    continue
                pno = str(al["part_no"]).strip()
                if pno in p1_rule2_req and str(al["rule"]).strip() != "RULE-2":
                    errs.append(f"[P2.p2c] {pno} 存在表面处理费，必须使用 RULE-2")

        routing = payload["p2d"].get("routing")
        if not isinstance(routing, list) or not routing:
            errs.append("[P2.p2d] 'routing' 必须为非空列表")
        else:
            for i, rt in enumerate(routing):
                if not isinstance(rt, dict) or not str(rt.get("fn_id", "") or "").strip() or not str(rt.get("fmea_s_chain", "") or "").strip():
                    errs.append(f"[P2.p2d] routing[{i}] 必须含非空 'fn_id' 与 'fmea_s_chain'")
                    continue
                rfid = str(rt.get("fn_id", "")).strip()
                rcls = str(rt.get("node_class", "") or "").upper()
                rwp = str(rt.get("why_parent", "") or "").strip()
                if (rfid in elim_ids or rcls == "ELIM") and rwp not in ("—", "-", ""):
                    errs.append(f"[P2.p2d] ELIM 冗余功能 {rfid} 的 routing.why_parent 必须为 '—' (实得 {rwp!r})")

    elif ph == "P3":
        pages = payload.get("pages")
        if not isinstance(pages, dict):
            return ["[P3] 缺少顶层对象字段 'pages'"]
        all_clusters_by_fn: Dict[str, Set[str]] = {}
        waived_cnt = 0
        for code in ("P3-1", "P3-2", "P3-3", "P3-4", "P3-5"):
            pg = pages.get(code)
            if not isinstance(pg, dict):
                errs.append(f"[P3] pages 缺少页键 '{code}'")
                continue
            waiver_obj = pg.get("applicability_waiver") if isinstance(pg.get("applicability_waiver"), dict) else {}
            st = str(pg.get("status") or waiver_obj.get("status") or "ACTIVE").strip().upper()
            if st not in {"ACTIVE", "WAIVED"}:
                errs.append(f"[P3.{code}] status={st!r} 非法，须为 ACTIVE 或 WAIVED")
                continue
            if st == "WAIVED":
                waived_cnt += 1
                wr = str(pg.get("waiver_reason") or waiver_obj.get("waiver_reason") or "").strip()
                cn = pg.get("checked_against_fast_nodes") or waiver_obj.get("checked_against_fast_nodes")
                if len(wr) < 10:
                    errs.append(f"[P3.{code}] WAIVED 页缺少 >=10 字 'waiver_reason'")
                if not isinstance(cn, list) or not cn:
                    errs.append(f"[P3.{code}] WAIVED 页缺少非空 'checked_against_fast_nodes'")
                if pg.get("ideas"):
                    errs.append(f"[P3.{code}] WAIVED 页 'ideas' 必须为空列表 []")
                continue

            if not isinstance(pg.get("ammo_pack"), dict) or not pg["ammo_pack"]:
                errs.append(f"[P3.{code}] ACTIVE 页缺少非空 'ammo_pack' dict")
            rm = pg.get("reasoning_matrix")
            rids: Set[str] = set()
            if not isinstance(rm, list) or not rm:
                errs.append(f"[P3.{code}] ACTIVE 页缺少非空 'reasoning_matrix' 列表")
            else:
                req_k = P3_REASONING_REQUIRED_KEYS[code]
                for idx, ent in enumerate(rm):
                    if not isinstance(ent, dict):
                        errs.append(f"[P3.{code}] reasoning_matrix[{idx}] 必须为 dict（严禁口号字符串）")
                        continue
                    miss = sorted(req_k - set(ent.keys()))
                    if miss:
                        errs.append(f"[P3.{code}] reasoning_matrix[{idx}] 缺少必填键 {miss}")
                    if code == "P3-2":
                        ttool = str(ent.get("triz_tool", "") or "").strip().upper()
                        ptxt = str(ent.get("inventive_principle_no_and_name", "") or "").strip()
                        if ttool in ("TECH_CONTRADICTION", "PHYS_SEPARATION") and not re.search(r"#\s*\d+", ptxt):
                            errs.append(f"[P3.P3-2] reasoning_matrix[{idx}] 矛盾/分离工具必须标注 #N TRIZ 原理编号: {ptxt!r}")
                    rid = str(ent.get("reasoning_id", "") or "").strip()
                    if rid:
                        rids.add(rid)

            ideas = pg.get("ideas")
            if not isinstance(ideas, list) or not ideas:
                errs.append(f"[P3.{code}] ACTIVE 页缺少非空 'ideas' 列表")
            else:
                req_idea_str = (
                    "idea_id",
                    "optimization_level",
                    "source_p2_channel",
                    "fast_route_ref",
                    "derived_from_reasoning_id",
                    "bom_feature_anchor",
                    "offsetting_cost_risk",
                    "description",
                    "saving_derivation",
                    "evidence_source",
                )
                for idx, it in enumerate(ideas):
                    if not isinstance(it, dict):
                        errs.append(f"[P3.{code}] ideas[{idx}] 必须为 dict")
                        continue
                    for rk in req_idea_str:
                        if not str(it.get(rk, "") or "").strip():
                            errs.append(f"[P3.{code}] ideas[{idx}] 缺少必填字段 '{rk}'")
                    if it.get("optimization_level") and it["optimization_level"] not in ALLOWED_OPT_LEVELS:
                        errs.append(f"[P3.{code}] ideas[{idx}].optimization_level={it['optimization_level']!r} 非法")
                    if it.get("source_p2_channel") and it["source_p2_channel"] not in ALLOWED_SOURCE_CHANNELS:
                        errs.append(f"[P3.{code}] ideas[{idx}].source_p2_channel={it['source_p2_channel']!r} 非法")
                    if not isinstance(it.get("target_fn_ids"), list) or not it["target_fn_ids"]:
                        errs.append(f"[P3.{code}] ideas[{idx}].target_fn_ids 必须为非空列表")
                    if not isinstance(it.get("target_part_nos"), list) or not it["target_part_nos"]:
                        errs.append(f"[P3.{code}] ideas[{idx}].target_part_nos 必须为非空列表")
                    if it.get("estimated_saving_pct") is None or not isinstance(it.get("estimated_saving_pct"), (int, float)):
                        errs.append(f"[P3.{code}] ideas[{idx}].estimated_saving_pct 必须为数字")
                    if rids and it.get("derived_from_reasoning_id") and it["derived_from_reasoning_id"] not in rids:
                        errs.append(f"[P3.{code}] ideas[{idx}].derived_from_reasoning_id={it['derived_from_reasoning_id']!r} 未在本页 reasoning_matrix 中定义")

                    bc_grade = str(it.get("bc_cost_grade", "") or "").strip().upper()
                    bc_src = str(it.get("bc_cost_source", "") or "").strip()
                    if not bc_grade:
                        errs.append(f"[P3.{code}] ideas[{idx}] 缺少必填字段 'bc_cost_grade'")
                    elif bc_grade not in ALLOWED_BC_GRADES:
                        errs.append(f"[P3.{code}] ideas[{idx}].bc_cost_grade={bc_grade!r} 非法")
                    elif bc_grade == "QUOTED_VENDOR" and not BC_QUOTE_SOURCE_RE.match(bc_src):
                        errs.append(f"[P3.{code}] ideas[{idx}] 声明 QUOTED_VENDOR 时 bc_cost_source 必须符合 (QUOTE|INPUT|CONTRACT|RESEARCH):...")
                    if not bc_src:
                        errs.append(f"[P3.{code}] ideas[{idx}] 缺少必填字段 'bc_cost_source'")

                    ck = qa_normalize_mutex_cluster_key(it)
                    for fid in (it.get("target_fn_ids") or []):
                        all_clusters_by_fn.setdefault(str(fid), set()).add(ck)

        if waived_cnt > 2:
            errs.append(f"[P3] WAIVED 方法论页数量={waived_cnt} 超过上限 2 页")

        p2a_doc = _safe_load_run_json(os.path.join("P2", "p2a_functions.json"))
        p2c_doc = _safe_load_run_json(os.path.join("P2", "p2c_value_matrix.json"))
        p1_doc = _safe_load_run_json(os.path.join("P1", "p1_cost_baseline.json"))
        p0_doc = _safe_load_run_json(os.path.join("P0", "p0_inspection.json"))
        if p2a_doc and p2c_doc and p1_doc:
            if p0_doc and isinstance(p0_doc.get("target_group", {}).get("leaf_parts"), list):
                leaf_cnt = len(p0_doc["target_group"]["leaf_parts"])
            else:
                leaf_cnt = sum(
                    1
                    for ln in p1_doc.get("lines", [])
                    if not str(ln.get("category", "")).endswith("组装工序") and ln.get("category") != "ASSY_PROC"
                )
            elim_ids_p2a = {str(x) for x in (p2a_doc.get("elim_pool_ids") or [])}
            t_waivers = payload.get("target_waivers") if isinstance(payload.get("target_waivers"), dict) else {}
            must_targets: List[str] = []
            for d in p2c_doc.get("function_diagnosis", []):
                if d.get("channel") in ("LV-A", "LV-B", "ELIM"):
                    must_targets.append(str(d["fn_id"]))
            for hid in p2a_doc.get("harmful_ids", []):
                must_targets.append(str(hid))
            for tgt in must_targets:
                min_clus = 1 if (leaf_cnt <= 8 or tgt in elim_ids_p2a) else 2
                c_cnt = len(all_clusters_by_fn.get(tgt, set()))
                if c_cnt < min_clus:
                    tw = t_waivers.get(tgt)
                    if isinstance(tw, dict) and tw.get("status") == "NO_VIABLE_SOLUTION_WAIVER" and len(str(tw.get("reason", "")).strip()) >= 10:
                        continue
                    errs.append(f"[P3] P3-6 靶点 {tgt} 独立簇数={c_cnt} < 最小要求 {min_clus} (leaf_count={leaf_cnt})")

    elif ph == "P4":
        ws = payload.get("weights")
        if ws is not None:
            if not isinstance(ws, list) or len(ws) != 5 or not all(isinstance(x, (int, float)) for x in ws) or any(abs(float(x) - fw) > 1e-6 for x, fw in zip(ws, QA_FROZEN_WEIGHTS)):
                errs.append(f"[P4] 'weights' 必须严格等于冻结标尺 {QA_FROZEN_WEIGHTS}")
        evals = payload.get("evaluations")
        if not isinstance(evals, list) or not evals:
            errs.append("[P4] 'evaluations' 必须为非空列表")
        else:
            for idx, ev in enumerate(evals):
                if not isinstance(ev, dict):
                    errs.append(f"[P4] evaluations[{idx}] 必须为 dict")
                    continue
                for rk in ("idea_id", "final_decision", "proposal_group"):
                    if not str(ev.get(rk, "") or "").strip():
                        errs.append(f"[P4] evaluations[{idx}] 缺少必填字段 '{rk}'")
                sc = ev.get("scores")
                if not isinstance(sc, list) or len(sc) != 5 or not all(isinstance(v, int) and 1 <= v <= 5 for v in sc):
                    errs.append(f"[P4] evaluations[{idx}].scores 必须为 5 个 1..5 整数")

        fms = payload.get("fmea_rows")
        if not isinstance(fms, list) or not fms:
            errs.append("[P4] 'fmea_rows' 必须为非空列表")
        else:
            for idx, fm in enumerate(fms):
                if not isinstance(fm, dict):
                    errs.append(f"[P4] fmea_rows[{idx}] 必须为 dict")
                    continue
                for rk in ("fmea_id", "fn_id", "carrier", "failure_mode", "vave_risk_req", "related_proposal"):
                    if not str(fm.get(rk, "") or "").strip():
                        errs.append(f"[P4] fmea_rows[{idx}] 缺少必填字段 '{rk}'")
                for sod_k in ("S", "O", "D"):
                    v = fm.get(sod_k)
                    if not isinstance(v, int) or v < 1 or v > 10:
                        errs.append(f"[P4] fmea_rows[{idx}].{sod_k} 必须为 1..10 整数")

    elif ph == "P5":
        if "fx_usd_cny" in payload and payload["fx_usd_cny"] is not None:
            if not isinstance(payload["fx_usd_cny"], (int, float)) or float(payload["fx_usd_cny"]) <= 0:
                errs.append("[P5] 'fx_usd_cny' 必须为 > 0 数值")
        if "mutex_primary_override" in payload and payload["mutex_primary_override"] is not None:
            if not isinstance(payload["mutex_primary_override"], dict):
                errs.append("[P5] 'mutex_primary_override' 必须为 dict")
        if "independent_reviewer" in payload and payload["independent_reviewer"] is not None:
            if not isinstance(payload["independent_reviewer"], str) or not payload["independent_reviewer"].strip():
                errs.append("[P5] 'independent_reviewer' 若填值必须为非空字符串")
        if "proposals" in payload and payload["proposals"] is not None:
            props = payload["proposals"]
            if not isinstance(props, dict):
                errs.append("[P5] 'proposals' 必须为以 PROP-xx 为键的 dict")
            else:
                for pcode, pdata in props.items():
                    if not isinstance(pdata, dict):
                        errs.append(f"[P5] proposals.{pcode} 必须为 dict")
                        continue
                    for nk in ("tooling_b_cny", "validation_c_cny"):
                        if nk in pdata and pdata[nk] is not None:
                            if not isinstance(pdata[nk], (int, float)) or float(pdata[nk]) < 0:
                                errs.append(f"[P5] proposals.{pcode}.{nk} 必须为 >= 0 数值")
    else:
        errs.append(f"不支持的 Schema 校验阶段: {phase}")

    return errs
