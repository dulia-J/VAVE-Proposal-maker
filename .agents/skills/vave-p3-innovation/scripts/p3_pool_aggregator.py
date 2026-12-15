# -*- coding: utf-8 -*-
"""
P3-1 ~ P3-5 五维创新页落盘与 P3-6 多维创意收敛总池聚合校验脚本。
- 校验 P2 门禁 PASS
- 校验 5 页每页 >= 3 条创意、绑定真实 BOM 件号、L2/L3 优化层级、降幅推导公式与诚实黄签
- 发散期 100% 零淘汰收敛至 P3-6，验证所有 LV-A / LV-B / ELIM / H 靶点均被 >= 2 条创意覆盖
"""

from __future__ import annotations

import argparse
import ast
import json
import os
import re
import sys
from datetime import datetime, timezone
from typing import Any, Dict, List, Optional, Set, Tuple

QA_SCRIPT_DIR = os.path.abspath(
    os.path.join(os.path.dirname(__file__), "..", "..", "vave-qa-gatekeeper", "scripts")
)
if QA_SCRIPT_DIR not in sys.path:
    sys.path.insert(0, QA_SCRIPT_DIR)
P0_SCRIPT_DIR = os.path.abspath(
    os.path.join(os.path.dirname(__file__), "..", "..", "vave-p0-p1-intake-cost", "scripts")
)
if P0_SCRIPT_DIR not in sys.path:
    sys.path.insert(0, P0_SCRIPT_DIR)
from contamination_guard import verify_run_path_isolation, verify_upstream_gate_integrity
from p0_input_validator import COST_DICT

METHOD_PAGES = [
    ("P3-1", "p3_1_first_principles.json", "P3-1 第一性原理"),
    ("P3-2", "p3_2_triz.json", "P3-2 TRIZ矛盾与裁剪"),
    ("P3-3", "p3_3_benchmark.json", "P3-3 竞品拆解对标"),
    ("P3-4", "p3_4_dfma_ecrs.json", "P3-4 DFMA与ECRS"),
    ("P3-5", "p3_5_material_bop.json", "P3-5 材工切换与平台化"),
]

VALID_OPT_LEVELS = {"L1系统架构级", "L2跨组件架构级", "L3穿透单件级", "Ln底层单件级"}
ALLOWED_PROTECT_ACTIONS = {"yield_nesting", "process_efficiency", "non_load_topology"}
VALID_SOURCE_CHANNELS = {"LV-A", "LV-B", "ELIM", "H*", "HARMFUL", "MONITOR", "PROTECT"}
ALLOWED_BC_GRADES = {"QUOTED_VENDOR", "ESTIMATED_ENGINEERING", "ZERO_INVESTMENT"}
ALLOWED_CURRENCIES = {"CNY", "USD", "EUR", "JPY"}
MAX_WAIVED_PAGES = 2
BC_QUOTE_SOURCE_RE = re.compile(r"^(QUOTE|INPUT|CONTRACT|RESEARCH):.+")
PROTECT_DEGRADE_RE = re.compile(
    r"(降规|减容|减电容量|削弱强度|取消防腐|取消密封|取消电泳|去掉防腐|去掉密封|降低绝缘|降载流|无补偿减薄|削弱防护)"
)
TRIZ_40_PRINCIPLES: Dict[int, Tuple[str, ...]] = {
    1: ("分割", "SEGMENTATION"),
    2: ("抽取", "提取", "分离", "EXTRACTION", "SEPARATION"),
    3: ("局部质量", "LOCAL QUALITY"),
    4: ("非对称", "不对称", "ASYMMETRY"),
    5: ("合并", "组合", "MERGING"),
    6: ("多用性", "多功能", "UNIVERSALITY"),
    7: ("嵌套", "套装", "NESTED"),
    8: ("重量补偿", "反重量", "ANTI-WEIGHT"),
    9: ("预先反作用", "PRELIMINARY ANTI-ACTION"),
    10: ("预先作用", "PRELIMINARY ACTION"),
    11: ("事先防范", "事前防范", "BEFOREHAND CUSHIONING"),
    12: ("等势", "EQUIPOTENTIALITY"),
    13: ("反向", "逆向", "THE OTHER WAY ROUND"),
    14: ("曲面", "中空", "SPHEROIDALITY", "CURVATURE"),
    15: ("动态", "DYNAMICS"),
    16: ("未达到", "过度", "PARTIAL OR EXCESSIVE"),
    17: ("维数", "空间维", "ANOTHER DIMENSION"),
    18: ("机械振动", "振动", "MECHANICAL VIBRATION"),
    19: ("周期性", "PERIODIC ACTION"),
    20: ("连续性", "CONTINUITY"),
    21: ("紧急", "快速通过", "SKIPPING"),
    22: ("变害为利", "BLESSING IN DISGUISE"),
    23: ("反馈", "FEEDBACK"),
    24: ("中介物", "INTERMEDIARY"),
    25: ("自服务", "SELF-SERVICE"),
    26: ("复制", "COPYING"),
    27: ("廉价替代", "CHEAP SHORT-LIVING"),
    28: ("机械系统", "替代机械", "MECHANICS SUBSTITUTION"),
    29: ("气压", "液压", "PNEUMATICS"),
    30: ("柔性壳体", "薄膜", "FLEXIBLE SHELLS"),
    31: ("多孔", "POROUS"),
    32: ("改变颜色", "COLOR"),
    33: ("同质", "HOMOGENEITY"),
    34: ("抛弃", "再生", "DISCARDING"),
    35: ("物理", "化学参数", "弹性化", "PARAMETER CHANGES"),
    36: ("相变", "PHASE TRANSITIONS"),
    37: ("热膨胀", "THERMAL EXPANSION"),
    38: ("氧化", "OXIDANTS"),
    39: ("惰性", "INERT"),
    40: ("复合", "COMPOSITE"),
}
PART_ARG_FUNCS = (
    "CI",
    "MAT_CI",
    "PROC_CI",
    "FINISH_CI",
    "BOP_CI",
    "MAT_RATIO",
    "PROC_RATIO",
    "FINISH_RATIO",
)
PART_CALL_RE = re.compile(
    r"\b(" + "|".join(PART_ARG_FUNCS) + r")\s*\(\s*([^()\"']+?)\s*\)"
)
PCT_RE = re.compile(r"(?<![A-Za-z0-9_])(\d+(?:\.\d+)?)\s*%")


def _now_iso() -> str:
    return datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")


def _strip_trailing_note(expr: str) -> str:
    """仅剥离算式末尾含文字说明的括号注释（保留合法数学括号与函数调用）。"""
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


def _split_top_level_eq(expr: str) -> Tuple[str, Optional[str]]:
    """仅在括号深度为 0 时按 '=' 分割左右两侧（不影响 CI(PART=0.03) 内部 '='）。"""
    depth = 0
    for i, ch in enumerate(expr):
        if ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
        elif ch == "=" and depth == 0:
            return expr[:i].strip(), expr[i + 1 :].strip()
    return expr.strip(), None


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

    # Check BOM descendants via snapshot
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

    matched = [ln for ln in p1_lines if ln["part_no"] in desc or ln.get("l2_sub_id") == tp]
    return matched


def _resolve_part_entry(token: str, p1: Dict[str, Any], snapshot: Dict[str, Any]) -> Dict[str, Any]:
    tok = token.strip()
    p1_lines = p1.get("lines", [])
    by_no = {x["part_no"]: x for x in p1_lines}
    if tok in by_no:
        return by_no[tok]
    if tok in p1.get("l2_summary", {}):
        ci_v = float(p1["l2_summary"][tok])
        sub_lines = _compute_subtree_lines(tok, p1, snapshot)
        return {
            "part_no": tok,
            "ci_share": ci_v,
            "est_index": sum(x["est_index"] for x in sub_lines) or (ci_v * p1.get("est_index_sum", 0.0)),
            "mat_cost": sum(x["mat_cost"] for x in sub_lines),
            "proc_cost": sum(x["proc_cost"] for x in sub_lines),
            "finish_cost": sum(x["finish_cost"] for x in sub_lines),
            "bop_or_assy": sum(x["bop_or_assy"] for x in sub_lines),
        }
    sub_lines = _compute_subtree_lines(tok, p1, snapshot)
    if sub_lines and any(r.get("part_no") == tok for r in snapshot.get("bom_rows", [])):
        return {
            "part_no": tok,
            "ci_share": sum(x["ci_share"] for x in sub_lines),
            "est_index": sum(x["est_index"] for x in sub_lines),
            "mat_cost": sum(x["mat_cost"] for x in sub_lines),
            "proc_cost": sum(x["proc_cost"] for x in sub_lines),
            "finish_cost": sum(x["finish_cost"] for x in sub_lines),
            "bop_or_assy": sum(x["bop_or_assy"] for x in sub_lines),
        }
    raise ValueError(f"CALC_UNKNOWN_PART: 算式引用了不存在的精确P1件号或子组件 '{tok}'（已禁止子串模糊匹配）")


def _preprocess_part_calls(expr: str) -> str:
    def _repl(match: re.Match) -> str:
        fn_name = match.group(1)
        arg_raw = match.group(2).strip()
        if "=" in arg_raw:
            p_tok, v_tok = arg_raw.split("=", 1)
            v_num = float(v_tok.strip().rstrip("%")) / (100.0 if "%" in v_tok else 1.0)
            return f"{fn_name}({json.dumps(p_tok.strip())}, {v_num})"
        return f"{fn_name}({json.dumps(arg_raw)})"

    s = PART_CALL_RE.sub(_repl, expr)
    s = PCT_RE.sub(r"(\1/100.0)", s)
    return s


def _eval_ast_node(node: ast.AST, funcs: Dict[str, Any]) -> float:
    if isinstance(node, ast.Expression):
        return _eval_ast_node(node.body, funcs)
    if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
        return float(node.value)
    if isinstance(node, ast.UnaryOp):
        v = _eval_ast_node(node.operand, funcs)
        if isinstance(node.op, ast.UAdd):
            return +v
        if isinstance(node.op, ast.USub):
            return -v
        raise ValueError(f"CALC_UNSUPPORTED_UNARY: {type(node.op).__name__}")
    if isinstance(node, ast.BinOp):
        lv = _eval_ast_node(node.left, funcs)
        rv = _eval_ast_node(node.right, funcs)
        if isinstance(node.op, ast.Add):
            return lv + rv
        if isinstance(node.op, ast.Sub):
            return lv - rv
        if isinstance(node.op, ast.Mult):
            return lv * rv
        if isinstance(node.op, ast.Div):
            if abs(rv) < 1e-12:
                raise ValueError("CALC_ZERO_DIVISION")
            return lv / rv
        raise ValueError(f"CALC_UNSUPPORTED_OP: {type(node.op).__name__}")
    if isinstance(node, ast.Call) and isinstance(node.func, ast.Name):
        fname = node.func.id
        if fname not in funcs or node.keywords:
            raise ValueError(f"CALC_FORBIDDEN_FUNC: {fname}")
        args: List[Any] = []
        for arg in node.args:
            if isinstance(arg, ast.Constant) and isinstance(arg.value, str):
                args.append(arg.value)
            else:
                args.append(_eval_ast_node(arg, funcs))
        return float(funcs[fname](*args))
    raise ValueError(f"CALC_INVALID_EXPR_NODE: {ast.dump(node)}")


def evaluate_calc_derivation(
    derivation: str,
    p1: Dict[str, Any],
    snapshot: Dict[str, Any],
    target_part_nos: List[str],
) -> Dict[str, Any]:
    raw = str(derivation or "").strip()
    if not raw.upper().startswith("CALC:"):
        raise ValueError(f"CALC_MISSING_PREFIX: saving_derivation 必须以 CALC: 开头: {raw}")
    body = _strip_trailing_note(raw[5:].strip())
    lhs_raw, rhs_raw = _split_top_level_eq(body)
    if not lhs_raw:
        raise ValueError(f"CALC_EMPTY_EXPR: {raw}")

    est_sum = float(p1.get("est_index_sum") or 0.0) or 1.0

    def _fn_ci(tok: str, inline_val: Optional[float] = None) -> float:
        entry = _resolve_part_entry(tok, p1, snapshot)
        actual = float(entry["ci_share"])
        if inline_val is not None and abs(actual - float(inline_val)) > 0.0005:
            raise ValueError(
                f"CALC_INLINE_CI_MISMATCH: {tok} 算式声明CI={inline_val:.4f} 与 P1实值 {actual:.4f} 不一致"
            )
        return actual

    def _fn_seg_ci(tok: str, field: str) -> float:
        entry = _resolve_part_entry(tok, p1, snapshot)
        return float(entry.get(field, 0.0)) / est_sum

    def _fn_seg_ratio(tok: str, field: str) -> float:
        entry = _resolve_part_entry(tok, p1, snapshot)
        denom = float(entry.get("est_index") or 0.0)
        return float(entry.get(field, 0.0)) / denom if denom > 1e-12 else 0.0

    funcs = {
        "CI": _fn_ci,
        "MAT_CI": lambda t: _fn_seg_ci(t, "mat_cost"),
        "PROC_CI": lambda t: _fn_seg_ci(t, "proc_cost"),
        "FINISH_CI": lambda t: _fn_seg_ci(t, "finish_cost"),
        "BOP_CI": lambda t: _fn_seg_ci(t, "bop_or_assy"),
        "MAT_RATIO": lambda t: _fn_seg_ratio(t, "mat_cost"),
        "PROC_RATIO": lambda t: _fn_seg_ratio(t, "proc_cost"),
        "FINISH_RATIO": lambda t: _fn_seg_ratio(t, "finish_cost"),
        "COST_DELTA": lambda old_v, new_v, base_v: (float(old_v) - float(new_v)) / float(base_v),
        "SUM": lambda *vals: sum(float(v) for v in vals),
        "MIN": lambda *vals: min(float(v) for v in vals),
        "MAX": lambda *vals: max(float(v) for v in vals),
    }

    lhs_prep = _preprocess_part_calls(lhs_raw)
    try:
        lhs_tree = ast.parse(lhs_prep, mode="eval")
    except SyntaxError as exc:
        raise ValueError(f"CALC_SYNTAX_ERROR: '{raw}' -> {exc}") from exc
    calc_val = _eval_ast_node(lhs_tree, funcs)

    if rhs_raw is not None:
        rhs_clean = _strip_trailing_note(rhs_raw)
        rhs_prep = _preprocess_part_calls(rhs_clean)
        try:
            rhs_tree = ast.parse(rhs_prep, mode="eval")
            rhs_val = _eval_ast_node(rhs_tree, funcs)
        except Exception as exc:
            raise ValueError(f"CALC_RHS_SYNTAX_ERROR: '{raw}' -> {exc}") from exc
        eq_tol = max(0.05 * abs(calc_val), 0.0015)
        if abs(calc_val - rhs_val) > eq_tol:
            raise ValueError(
                f"CALC_EQ_SELF_CONTRADICTION: '{raw}' 左端机算 {calc_val:.4%} != 右端声明 {rhs_val:.4%}"
            )

    cap_lines: Dict[str, float] = {}
    for tp in target_part_nos:
        for ln in _compute_subtree_lines(tp, p1, snapshot):
            cap_lines[ln["part_no"]] = float(ln["ci_share"])
    target_ci_cap = sum(cap_lines.values())

    return {
        "value": calc_val,
        "target_ci_cap": target_ci_cap,
    }


def _find_dict_materials_in_text(text: str) -> List[Tuple[str, float]]:
    """从文本中识别命中的 43 行成本字典材料及单价，按关键词长度降序去重。"""
    if not text:
        return []
    mats = COST_DICT.get("materials", {})
    sorted_keys = sorted(mats.keys(), key=len, reverse=True)
    hits: List[Tuple[str, float]] = []
    occupied: List[Tuple[int, int]] = []
    for k in sorted_keys:
        pat = re.compile(r"(?<![A-Za-z0-9])" + re.escape(k) + r"(?![A-Za-z0-9])", re.I)
        for m in pat.finditer(text):
            s, e = m.span()
            if any(not (e <= os_i or s >= oe_i) for os_i, oe_i in occupied):
                continue
            occupied.append((s, e))
            hits.append((k, float(mats[k][0])))
            break
    return hits


def normalize_mutex_cluster_key(idea: Dict[str, Any]) -> str:
    """将同互斥族编号（如 MUTEX-LCA-HSLA / MUTEX-LCA-ALU）归一到同一互斥组键 MUTEX-LCA。"""
    explicit_grp = str(idea.get("mutex_group", "") or "").strip()
    if explicit_grp:
        return explicit_grp.upper()
    raw_clus = str(idea.get("overlap_cluster_id", "") or "").strip()
    if raw_clus in ("", "STANDALONE", "-"):
        return str(idea.get("idea_id", "")).strip()
    up = raw_clus.upper()
    parts = up.split("-")
    if up.startswith("MUTEX-") and len(parts) >= 3:
        return "-".join(parts[:2])
    return raw_clus


def _validate_reasoning_matrix(
    code: str,
    page: Dict[str, Any],
    all_p2_fn_ids: Set[str],
    valid_parts: Set[str],
    has_teardown: bool,
    teardown_ref: str,
    safety_critical_parts: Optional[Set[str]] = None,
) -> Set[str]:
    """校验 P3-1~P3-5 五维方法论专属结构化 reasoning_matrix Schema，返回合法 reasoning_id 集合。"""
    rm = page.get("reasoning_matrix")
    if not isinstance(rm, list) or not rm:
        raise ValueError(f"REASONING_SCHEMA_VIOLATION: {code} 缺少非空结构化 reasoning_matrix 列表")

    schema_req: Dict[str, Set[str]] = {
        "P3-1": {"reasoning_id", "target_fn_id", "governing_physics_equation", "challenged_legacy_assumption", "theoretical_minimum_limit"},
        "P3-2": {"reasoning_id", "triz_tool", "target_or_harmful_node", "trimmed_part_and_new_carrier_or_improving_worsening_params", "inventive_principle_no_and_name"},
        "P3-3": {"reasoning_id", "dimension", "baseline_spec", "benchmark_a_spec", "benchmark_route_action", "teardown_verified"},
        "P3-4": {"reasoning_id", "scan_part_no", "q1_motion", "q2_diff_material", "q3_service", "q4_reg_boundary", "ecrs_action", "rationale"},
        "P3-5": {"reasoning_id", "current_spec", "candidate_spec", "dict_rate_delta", "boundary_limits", "mandatory_dv_pv_gate"},
    }
    req_keys = schema_req[code]
    r_ids: Set[str] = set()

    for idx, entry in enumerate(rm):
        if not isinstance(entry, dict):
            raise ValueError(
                f"REASONING_SCHEMA_VIOLATION: {code} reasoning_matrix[{idx}] 必须为结构化字典，禁止口号字符串: {entry!r}"
            )
        missing_k = sorted(req_keys - set(entry.keys()))
        if missing_k:
            raise ValueError(f"REASONING_SCHEMA_VIOLATION: {code} reasoning_matrix[{idx}] 缺少必填字段 {missing_k}")
        for k in req_keys:
            val = entry[k]
            if isinstance(val, bool):
                continue
            if val is None or not str(val).strip():
                raise ValueError(f"REASONING_SCHEMA_VIOLATION: {code} reasoning_matrix[{idx}].{k} 不得为空")

        rid = str(entry["reasoning_id"]).strip()
        if rid in r_ids:
            raise ValueError(f"REASONING_SCHEMA_VIOLATION: {code} 存在重复 reasoning_id={rid}")
        r_ids.add(rid)

        if code == "P3-1":
            tfn = str(entry["target_fn_id"]).strip()
            if tfn not in all_p2_fn_ids:
                raise ValueError(f"REASONING_SCHEMA_VIOLATION: P3-1 {rid} target_fn_id={tfn} 不在P2功能集合中")
        elif code == "P3-2":
            t_tool = str(entry["triz_tool"]).strip()
            if t_tool not in {"TRIMMING", "TECH_CONTRADICTION", "PHYS_SEPARATION"}:
                raise ValueError(f"REASONING_SCHEMA_VIOLATION: P3-2 {rid} triz_tool={t_tool} 非法")
            princ_txt = str(entry["inventive_principle_no_and_name"]).strip()
            nums = [int(m) for m in re.findall(r"#\s*(\d+)", princ_txt)]
            if t_tool in ("TECH_CONTRADICTION", "PHYS_SEPARATION") and not nums:
                raise ValueError(f"REASONING_SCHEMA_VIOLATION: P3-2 {rid} 矛盾/分离工具必须标明 #N TRIZ原理编号: {princ_txt}")
            for p_num in nums:
                if p_num not in TRIZ_40_PRINCIPLES:
                    raise ValueError(f"REASONING_SCHEMA_VIOLATION: P3-2 {rid} TRIZ原理编号 #{p_num} 超出 1..40 范围")
                kw_tuple = TRIZ_40_PRINCIPLES[p_num]
                up_princ = princ_txt.upper()
                if not any(kw in up_princ for kw in kw_tuple):
                    raise ValueError(
                        f"REASONING_SCHEMA_VIOLATION: P3-2 {rid} TRIZ原理 #{p_num} 名称不匹配(应含 {kw_tuple[0]}): {princ_txt}"
                    )
            if 31 in nums and safety_critical_parts:
                node_blob = f"{entry.get('target_or_harmful_node', '')} {entry.get('trimmed_part_and_new_carrier_or_improving_worsening_params', '')}"
                linked_safety = any(
                    it.get("derived_from_reasoning_id") == rid and (set(it.get("target_part_nos", [])) & safety_critical_parts)
                    for it in page.get("ideas", [])
                )
                if linked_safety or any(sp in node_blob for sp in safety_critical_parts):
                    raise ValueError(
                        f"TRIZ_PRINCIPLE_MISMATCH: P3-2 {rid} 禁止对安全关键承力件直接套用 #31 多孔原理"
                    )
        elif code == "P3-3":
            act = str(entry["benchmark_route_action"]).strip()
            if act not in {"DIRECT_ADOPT", "ADAPT", "AVOID"}:
                raise ValueError(f"REASONING_SCHEMA_VIOLATION: P3-3 {rid} benchmark_route_action={act} 非法")
            if not isinstance(entry["teardown_verified"], bool):
                raise ValueError(f"REASONING_SCHEMA_VIOLATION: P3-3 {rid} teardown_verified 必须为布尔值")
            if entry["teardown_verified"] and (not has_teardown or not teardown_ref):
                raise ValueError(f"REASONING_SCHEMA_VIOLATION: P3-3 {rid} 声明 teardown_verified=True 但页级无实件拆解报告或出处")
        elif code == "P3-4":
            spn = str(entry["scan_part_no"]).strip()
            if spn not in valid_parts:
                raise ValueError(f"REASONING_SCHEMA_VIOLATION: P3-4 {rid} scan_part_no={spn} 不在真实BOM中")
            for qk in ("q1_motion", "q2_diff_material", "q3_service", "q4_reg_boundary"):
                if str(entry[qk]).strip() not in {"Y", "N"}:
                    raise ValueError(f"REASONING_SCHEMA_VIOLATION: P3-4 {rid}.{qk} 必须为 Y/N")
            ecrs_act = str(entry["ecrs_action"]).strip()
            if ecrs_act not in {"E", "C", "R", "S"}:
                raise ValueError(f"REASONING_SCHEMA_VIOLATION: P3-4 {rid}.ecrs_action 必须为 E/C/R/S")
            q1 = str(entry["q1_motion"]).strip()
            q2 = str(entry["q2_diff_material"]).strip()
            q3 = str(entry["q3_service"]).strip()
            q4 = str(entry["q4_reg_boundary"]).strip()
            if ecrs_act == "E" and any(qv == "Y" for qv in (q1, q2, q3, q4)):
                raise ValueError(
                    f"DFMA_ECRS_CONTRADICTION: P3-4 {rid} 存在运动/异材/维修/法规边界(Q1..Q4有Y)时禁止直接消除(E)"
                )
            if ecrs_act == "C" and q1 == "Y":
                raise ValueError(
                    f"DFMA_ECRS_CONTRADICTION: P3-4 {rid} 存在相对运动需求(q1_motion=Y)时禁止强行刚性合并(C)"
                )
        elif code == "P3-5":
            cur_hits = _find_dict_materials_in_text(str(entry["current_spec"]))
            cand_hits = _find_dict_materials_in_text(str(entry["candidate_spec"]))
            delta_txt = str(entry["dict_rate_delta"]).strip()
            if cur_hits and cand_hits:
                m_old, p_old = cur_hits[0]
                m_new, p_new = cand_hits[0]
                if m_new != m_old and p_new > p_old * 1.05:
                    if re.match(r"^\s*[-−]|单价下降|材料降价|降价", delta_txt) and not re.search(r"\+|上升|上涨|提高|增本", delta_txt):
                        raise ValueError(
                            f"MATERIAL_COST_DIRECTION_VIOLATION: P3-5 {rid} {m_old}({p_old:.2f}/kg)->{m_new}({p_new:.2f}/kg) 为高单价切换，dict_rate_delta={delta_txt!r} 严禁反向标注降价"
                        )

    return r_ids


def _check_phantom_features(
    idea: Dict[str, Any],
    p1: Dict[str, Any],
    snapshot: Dict[str, Any],
) -> None:
    """Anti-Phantom-Feature: 拦截凭空虚构 BOM 中不存在的特征或跨品类强挂工艺。"""
    iid = idea["idea_id"]
    desc_txt = str(idea.get("description", "") or "")
    anchor_txt = str(idea.get("bom_feature_anchor", "") or "")
    t_parts = list(idea.get("target_part_nos", []))

    snap_by_no = {str(r.get("part_no", "")).strip(): r for r in snapshot.get("bom_rows", []) if str(r.get("part_no", "")).strip()}
    p1_items: List[Dict[str, Any]] = []
    bom_items: List[Dict[str, Any]] = []
    seen_p1: Set[str] = set()
    seen_bom: Set[str] = set()
    for tp in t_parts:
        for ln in _compute_subtree_lines(tp, p1, snapshot):
            if ln["part_no"] not in seen_p1:
                seen_p1.add(ln["part_no"])
                p1_items.append(ln)
            raw_no = ln["part_no"][5:] if ln["part_no"].startswith("PROC-") and not ln["part_no"].endswith(("-EOL", "-ASSY", "-ED")) else ln["part_no"]
            if raw_no in snap_by_no and raw_no not in seen_bom:
                seen_bom.add(raw_no)
                bom_items.append(snap_by_no[raw_no])
        if tp in snap_by_no and tp not in seen_bom:
            seen_bom.add(tp)
            bom_items.append(snap_by_no[tp])

    if re.search(r"(?:取消|去|去除|砍掉|砍除|省去).{0,12}(?:电泳|镀[银锡锌镍]?|三防漆|Logo|喷漆|喷粉|阳极氧化|达克罗)", desc_txt, re.I):
        has_finish_bom = any(str(b.get("finish_intent", "") or "").strip() not in ("", "无") for b in bom_items)
        has_finish_p1 = any(float(x.get("finish_cost", 0.0) or 0.0) > 0 for x in p1_items)
        if not (has_finish_bom or has_finish_p1):
            raise ValueError(
                f"PHANTOM_FEATURE: {iid} 声称取消/改造表面处理或Logo，但目标件 {t_parts} 上游BOM finish_intent='无' 且 finish_cost=0"
            )

    if re.search(r"(?:取消|去除|省去|砍掉).{0,10}(?:装饰|饰条|铭牌|标识|贴膜|纹理|嵌件|织物)", desc_txt):
        bom_blob = " ".join(
            f"{b.get('part_name','')} {b.get('finish_intent','')} {b.get('function_hint','')} {b.get('note','')}"
            for b in bom_items
        )
        if not any(tok in bom_blob for tok in ("装饰", "饰条", "铭牌", "标识", "贴膜", "纹理", "嵌件", "织物")):
            raise ValueError(
                f"PHANTOM_FEATURE: {iid} 声称消减BOM中不存在的装饰/织物/标识特征 (目标件 {t_parts} 无此特征记录)"
            )

    if re.search(r"(?:减少|砍|取消|削减|精简|降低).{0,8}(?:焊点|点焊|RSW)", desc_txt, re.I):
        has_weld = any(float(b.get("weld_count") or 0.0) > 0 or b.get("process_family") == "welding" for b in bom_items)
        if not has_weld:
            raise ValueError(
                f"PHANTOM_FEATURE: {iid} 声称削减焊点，但目标件 {t_parts} 上游BOM weld_count=0 且非焊接工艺"
            )

    if re.search(r"(微发泡|MuCell|注塑减薄|双色注塑|热流道)", desc_txt, re.I) and bom_items:
        if all(b.get("make_or_buy") == "外购BOP" for b in bom_items):
            raise ValueError(
                f"PHANTOM_FEATURE: {iid} 禁止将注塑/微发泡工艺强挂到纯外购BOP整机件 {t_parts}"
            )

    if bom_items:
        for attr_k, attr_v in re.findall(r"\b(material|process|finish|vis)\s*=\s*([^;,\s]+)", anchor_txt, re.I):
            ak = attr_k.lower()
            av = attr_v.strip()
            if ak == "material":
                if not any(av in str(b.get("material_grade", "") or "") for b in bom_items):
                    raise ValueError(f"PHANTOM_FEATURE: {iid} bom_feature_anchor '{attr_k}={av}' 与目标件材料不符")
            elif ak == "process":
                if not any(av in str(b.get("process_family", "") or "") for b in bom_items):
                    raise ValueError(f"PHANTOM_FEATURE: {iid} bom_feature_anchor '{attr_k}={av}' 与目标件工艺族不符")
            elif ak == "finish":
                if av == "无":
                    if not any(str(b.get("finish_intent", "") or "") in ("", "无") for b in bom_items):
                        raise ValueError(f"PHANTOM_FEATURE: {iid} bom_feature_anchor 'finish=无' 与目标件不符")
                elif not any(av in str(b.get("finish_intent", "") or "") for b in bom_items):
                    raise ValueError(f"PHANTOM_FEATURE: {iid} bom_feature_anchor '{attr_k}={av}' 与目标件表面处理不符")
            elif ak == "vis":
                if not any(str(b.get("visibility_zone", "") or "").upper().startswith(av.upper()) for b in bom_items):
                    raise ValueError(f"PHANTOM_FEATURE: {iid} bom_feature_anchor '{attr_k}={av}' 与目标件可视分区不符")


def _check_material_cost_direction(
    idea: Dict[str, Any],
    snapshot: Dict[str, Any],
    p1: Dict[str, Any],
) -> None:
    """校验材料切换成本方向性：低单价基体材料切高单价材料（如铸铁->铝）不得无量化对冲净算正降本。"""
    sav = float(idea.get("estimated_saving_pct", 0.0) or 0.0)
    if sav <= 0 or idea.get("stage1_redline_test_fixture"):
        return
    iid = idea["idea_id"]
    desc_txt = str(idea.get("description", "") or "")
    deriv_txt = str(idea.get("saving_derivation", "") or "")
    off_risk = str(idea.get("offsetting_cost_risk", "") or "")
    off_pct = float(idea.get("offsetting_cost_pct", 0.0) or 0.0)

    snap_by_no = {str(r.get("part_no", "")).strip(): r for r in snapshot.get("bom_rows", []) if str(r.get("part_no", "")).strip()}
    bom_mats: List[Tuple[str, float]] = []
    mats_dict = COST_DICT.get("materials", {})
    for tp in idea.get("target_part_nos", []):
        for ln in _compute_subtree_lines(tp, p1, snapshot):
            raw_no = ln["part_no"][5:] if ln["part_no"].startswith("PROC-") and not ln["part_no"].endswith(("-EOL", "-ASSY", "-ED")) else ln["part_no"]
            b = snap_by_no.get(raw_no) or snap_by_no.get(tp)
            if b:
                mg = str(b.get("material_grade", "") or "").strip()
                for mk, mv in mats_dict.items():
                    if mk.lower() == mg.lower() or mk in mg:
                        bom_mats.append((mk, float(mv[0])))
                        break
    desc_hits = _find_dict_materials_in_text(desc_txt)
    if not (bom_mats and desc_hits):
        return
    base_min_name, base_min_price = min(bom_mats, key=lambda x: x[1])
    for cand_name, cand_price in desc_hits:
        if cand_name == base_min_name:
            continue
        if re.search(rf"(?:改用|切换为|替换为|升级为|转为|->|→)\s*{re.escape(cand_name)}", desc_txt, re.I) or (
            cand_price > base_min_price * 1.15 and re.search(r"(?:切换|替换|替代|改用|轻量化|铸铝)", desc_txt)
        ):
            if cand_price > base_min_price * 1.15:
                has_explicit_offset = (
                    off_pct > 0.0
                    and ("COST_DELTA" in deriv_txt.upper() or "-" in deriv_txt)
                    and re.search(r"单价上涨|单价上升|材料增本|原料涨价|压铸|热处理", off_risk)
                )
                if not has_explicit_offset:
                    raise ValueError(
                        f"MATERIAL_COST_DIRECTION_VIOLATION: {iid} 拟将低单价基材 {base_min_name}({base_min_price:.2f}/kg) "
                        f"切换为高单价 {cand_name}({cand_price:.2f}/kg) 却宣称正降本 {sav:.2%}，"
                        "必须提供结构化 offsetting_cost_pct>0、净减法/COST_DELTA推导与单价上升对冲说明"
                    )


def compute_multiplicative_part_savings(
    ideas: List[Dict[str, Any]],
    p1: Dict[str, Any],
    snapshot: Dict[str, Any],
) -> List[Dict[str, Any]]:
    """对同一零件上的多独立簇正降幅方案执行同源聚类去重 + 乘法衰减汇总 1 - Π(1 - r_k)。"""
    p1_by_no = {x["part_no"]: x for x in p1.get("lines", [])}
    part_clusters: Dict[str, Dict[str, float]] = {}

    for it in ideas:
        sav = float(it.get("estimated_saving_pct", 0.0) or 0.0)
        if sav <= 0:
            continue
        if it.get("stage1_redline_test_fixture") or str(it.get("overlap_cluster_id", "")).upper().startswith("REJECT-TEST"):
            continue
        t_parts = list(it.get("target_part_nos", []))
        sub_lines: Dict[str, float] = {}
        for tp in t_parts:
            for ln in _compute_subtree_lines(tp, p1, snapshot):
                sub_lines[ln["part_no"]] = float(ln["ci_share"])
        cap_ci = sum(sub_lines.values())
        if cap_ci <= 1e-12:
            continue
        part_ratio = min(1.0, sav / cap_ci)
        clus_key = normalize_mutex_cluster_key(it)
        for pno in sub_lines:
            c_map = part_clusters.setdefault(pno, {})
            c_map[clus_key] = max(c_map.get(clus_key, 0.0), part_ratio)

    summary: List[Dict[str, Any]] = []
    for pno, c_map in part_clusters.items():
        if not c_map:
            continue
        rates = list(c_map.values())
        linear_part = sum(rates)
        remain = 1.0
        for r in rates:
            remain *= (1.0 - min(1.0, max(0.0, r)))
        net_part = 1.0 - remain
        ci_p = float(p1_by_no[pno]["ci_share"]) if pno in p1_by_no else 0.0
        summary.append({
            "part_no": pno,
            "part_name": p1_by_no[pno]["part_name"] if pno in p1_by_no else pno,
            "ci_part": round(ci_p, 8),
            "cluster_count": len(rates),
            "clusters": {k: round(v, 6) for k, v in c_map.items()},
            "linear_part_saving_pct": round(linear_part, 6),
            "net_part_saving_pct": round(net_part, 6),
            "net_assembly_saving_pct": round(net_part * ci_p, 6),
        })
    summary.sort(key=lambda x: x["net_assembly_saving_pct"], reverse=True)
    return summary


def run_p3(run_dir: str, p3_input_path: str, allow_redline_fixtures: bool = False) -> Dict[str, Any]:
    verify_run_path_isolation(run_dir, p3_input_path, "p3_input")
    verify_upstream_gate_integrity(run_dir, "P2")

    with open(os.path.join(run_dir, "P0", "input_snapshot.json"), "r", encoding="utf-8") as fp:
        snapshot = json.load(fp)
    with open(os.path.join(run_dir, "P0", "p0_inspection.json"), "r", encoding="utf-8") as fp:
        p0 = json.load(fp)
    with open(os.path.join(run_dir, "P1", "p1_cost_baseline.json"), "r", encoding="utf-8") as fp:
        p1 = json.load(fp)
    with open(os.path.join(run_dir, "P2", "p2c_value_matrix.json"), "r", encoding="utf-8") as fp:
        p2c = json.load(fp)
    with open(os.path.join(run_dir, "P2", "p2a_functions.json"), "r", encoding="utf-8") as fp:
        p2a = json.load(fp)
    with open(os.path.join(run_dir, "P2", "p2d_fast.json"), "r", encoding="utf-8") as fp:
        p2d = json.load(fp)
    with open(p3_input_path, "r", encoding="utf-8") as fp:
        inp = json.load(fp)

    valid_parts = {x["part_no"] for x in p1["lines"]}
    for x in p1["lines"]:
        valid_parts.add(x["l2_sub_id"])
    for r in snapshot.get("bom_rows", []):
        if str(r.get("part_no", "")).strip():
            valid_parts.add(str(r["part_no"]).strip())
    valid_parts.add(p1["assembly_part_no"])

    fn_channel_map = {d["fn_id"]: d["channel"] for d in p2c.get("function_diagnosis", [])}
    harmful_set = set(p2a.get("harmful_ids", []))
    elim_set = set(p2a.get("elim_pool_ids", []))
    all_p2_fn_ids = {f["fn_id"] for f in p2a.get("functions", [])}
    p2d_routing_ids = {r["fn_id"] for r in p2d.get("routing", [])}

    part_to_fns: Dict[str, Set[str]] = {}
    for row in p2c.get("allocations", []):
        part_to_fns[row["part_no"]] = {fid for fid, w in row.get("weights", {}).items() if float(w) > 1e-9}
    harmful_carriers: Dict[str, Set[str]] = {
        f["fn_id"]: set(f.get("carrier_part_nos", []))
        for f in p2a.get("functions", [])
        if f.get("is_harmful")
    }
    safety_critical_parts = {
        str(r.get("part_no", "")).strip()
        for r in snapshot.get("bom_rows", [])
        if str(r.get("part_no", "")).strip()
        and (str(r.get("safety_reg_flag", "")).strip().upper() == "Y" or str(r.get("safety_critical", "")).strip() == "是")
    }

    pages_out: Dict[str, Dict[str, Any]] = {}
    all_ideas: List[Dict[str, Any]] = []
    method_stats: List[Dict[str, Any]] = []
    waived_pages: List[Dict[str, Any]] = []
    seen_ids: Set[str] = set()
    active_page_cnt = 0

    for code, fname, default_label in METHOD_PAGES:
        page = inp["pages"].get(code)
        if not page:
            raise ValueError(f"缺少创新方法论页 {code}")

        waiver_obj = page.get("applicability_waiver") if isinstance(page.get("applicability_waiver"), dict) else {}
        page_status = str(page.get("status") or waiver_obj.get("status") or "ACTIVE").strip().upper()
        if page_status not in {"ACTIVE", "WAIVED"}:
            raise ValueError(f"{code} status={page_status} 非法，须为 ACTIVE 或 WAIVED")

        has_teardown = bool(page.get("has_physical_teardown_report", False))
        teardown_ref = str(page.get("teardown_source_ref", "") or "").strip()
        if code == "P3-3" and has_teardown and not teardown_ref:
            raise ValueError("P3-3 声明具备实件拆解报告但缺少 teardown_source_ref 出处溯源！")

        if page_status == "WAIVED":
            w_reason = str(page.get("waiver_reason") or waiver_obj.get("waiver_reason") or "").strip()
            checked_nodes = list(page.get("checked_against_fast_nodes") or waiver_obj.get("checked_against_fast_nodes") or [])
            if len(w_reason) < 10:
                raise ValueError(f"WAIVER_INVALID: {code} 豁免理由 waiver_reason 不少于 10 字")
            if not checked_nodes or any(n not in all_p2_fn_ids for n in checked_nodes):
                raise ValueError(f"WAIVER_INVALID: {code} checked_against_fast_nodes 必须非空且引用真实P2功能节点")
            ideas = list(page.get("ideas", []))
            if ideas:
                raise ValueError(f"WAIVER_INVALID: {code} 已声明 WAIVED，ideas 必须为空列表 []")
            waived_pages.append({"page_code": code, "waiver_reason": w_reason, "checked_against_fast_nodes": checked_nodes})
            pages_out[fname] = {
                "generated_at": _now_iso(),
                "page_code": code,
                "status": "WAIVED",
                "waiver_reason": w_reason,
                "checked_against_fast_nodes": checked_nodes,
                "method_name": page.get("method_name", default_label),
                "ammo_pack": page.get("ammo_pack", {}),
                "reasoning_matrix": page.get("reasoning_matrix", []),
                "has_physical_teardown_report": has_teardown,
                "teardown_source_ref": teardown_ref,
                "ideas": [],
            }
            method_stats.append({
                "page_code": code,
                "status": "WAIVED",
                "method_name": page.get("method_name", default_label),
                "idea_count": 0,
                "l2_arch_count": 0,
                "l3_part_count": 0,
                "max_saving_pct": 0.0,
                "targets_covered": [],
                "waiver_reason": w_reason,
            })
            continue

        active_page_cnt += 1
        page_reasoning_ids = _validate_reasoning_matrix(
            code, page, all_p2_fn_ids, valid_parts, has_teardown, teardown_ref, safety_critical_parts
        )
        ideas = list(page.get("ideas", []))
        if len(ideas) < 1:
            raise ValueError(f"{code} 活跃方法页创意数量不足 1 条 (实际 {len(ideas)})")

        l2_cnt = 0
        l3_cnt = 0
        max_sav = 0.0
        for idea in ideas:
            iid = idea["idea_id"]
            if iid in seen_ids:
                raise ValueError(f"重复创意 ID: {iid}")
            seen_ids.add(iid)

            is_redline_fixture = bool(
                idea.get("stage1_redline_test_fixture")
                or idea.get("stage1_override") == "REJECT"
                or idea.get("uncompensated_safety_thinning")
                or idea.get("frozen_hardpoint_violation")
                or idea.get("regulation_violation")
                or str(idea.get("overlap_cluster_id", "")).upper().startswith("REJECT-TEST")
                or "反面硬门禁测试例" in str(idea.get("description", ""))
                or "反面测试例" in str(idea.get("description", ""))
            )
            if is_redline_fixture and not allow_redline_fixtures:
                raise ValueError(
                    f"PRODUCTION_DUMMY_FIXTURE_BLOCKED: 生产创新池严禁混入人为构造的反面测试废案 {iid}"
                )

            opt_lvl = idea.get("optimization_level", "")
            if opt_lvl not in VALID_OPT_LEVELS:
                raise ValueError(f"{iid} 优化层级非法: {opt_lvl}")
            if "L1" in opt_lvl or "L2" in opt_lvl:
                l2_cnt += 1
            else:
                l3_cnt += 1

            t_parts = idea.get("target_part_nos", [])
            if not t_parts:
                raise ValueError(f"{iid} 缺少 target_part_nos")
            for tp in t_parts:
                if tp not in valid_parts:
                    raise ValueError(f"{iid} 引用了不存在的 BOM 件号: {tp}")

            if not idea.get("saving_derivation") or not idea.get("evidence_source"):
                raise ValueError(f"{iid} 缺少 saving_derivation 或 evidence_source")

            # Four-level Derivation Lineage validation (ISS-VAVE-01)
            src_ch = str(idea.get("source_p2_channel", "") or "").strip()
            fast_ref = str(idea.get("fast_route_ref", "") or "").strip()
            r_ref = str(idea.get("derived_from_reasoning_id", "") or "").strip()
            bom_anchor = str(idea.get("bom_feature_anchor", "") or "").strip()
            if src_ch not in VALID_SOURCE_CHANNELS:
                raise ValueError(f"UNGROUNDED_IDEA: {iid} source_p2_channel={src_ch!r} 非法，须属 {sorted(VALID_SOURCE_CHANNELS)}")
            if not fast_ref:
                raise ValueError(f"UNGROUNDED_IDEA: {iid} 缺少 fast_route_ref")
            if r_ref not in page_reasoning_ids:
                raise ValueError(f"UNGROUNDED_IDEA: {iid} derived_from_reasoning_id={r_ref!r} 未命中本页 {code} reasoning_matrix")
            if not bom_anchor:
                raise ValueError(f"UNGROUNDED_IDEA: {iid} 缺少 bom_feature_anchor")

            t_fns = list(idea.get("target_fn_ids", []))
            if not t_fns:
                raise ValueError(f"UNGROUNDED_IDEA: {iid} 缺少 target_fn_ids")
            if not any(fid in fast_ref for fid in t_fns if fid in p2d_routing_ids):
                raise ValueError(f"UNGROUNDED_IDEA: {iid} fast_route_ref={fast_ref!r} 未对齐 P2d 路由节点 {t_fns}")

            actual_channels = {
                ("H*" if f in harmful_set else fn_channel_map.get(f, "UNKNOWN"))
                for f in t_fns
            }
            norm_src_ch = "H*" if src_ch == "HARMFUL" else src_ch
            if norm_src_ch not in actual_channels:
                raise ValueError(
                    f"UNGROUNDED_IDEA: {iid} 声明 source_p2_channel={src_ch} 与靶点 {t_fns} 实际P2通道 {sorted(actual_channels)} 不一致"
                )

            # Target-part P2c intersection verification (ISS-P3-02)
            expanded_parts: Set[str] = set(t_parts)
            for tp in t_parts:
                for ln in _compute_subtree_lines(tp, p1, snapshot):
                    expanded_parts.add(ln["part_no"])
            for fid in t_fns:
                if fid in harmful_set:
                    if not (expanded_parts & harmful_carriers.get(fid, set())):
                        raise ValueError(
                            f"TARGET_PART_MISMATCH: {iid} 有害靶点 {fid} 与目标件 {t_parts} 在P2a载体中无交集"
                        )
                else:
                    if not any(fid in part_to_fns.get(ep, set()) for ep in expanded_parts):
                        raise ValueError(
                            f"TARGET_PART_MISMATCH: {iid} 靶点 {fid} 与目标件 {t_parts} 在P2c分配表中无非零交集(严禁跨件蹭靶点)"
                        )

            # Anti-Phantom-Feature verification (ISS-VAVE-03) & Material Cost Direction (V3-T04)
            _check_phantom_features(idea, p1, snapshot)
            _check_material_cost_direction(idea, snapshot, p1)

            # Offsetting cost risk mandatory disclosure (ISS-VAVE-05 & V3-T04)
            off_risk = str(idea.get("offsetting_cost_risk", "") or "").strip()
            if not off_risk:
                raise ValueError(f"MISSING_OFFSETTING_RISK: {iid} 缺少伴随增本对冲披露 offsetting_cost_risk")
            if idea.get("offsetting_cost_pct") is not None:
                off_pct_val = float(idea["offsetting_cost_pct"])
                if off_pct_val < 0:
                    raise ValueError(f"P3_NEGATIVE_OFFSETTING_COST: {iid}.offsetting_cost_pct={off_pct_val} 不得为负")
                idea["offsetting_cost_pct"] = round(off_pct_val, 6)

            # Structured B/C/LeadTime & B+C Provenance validation (ISS-P3-01, R2-02 & V3-T04)
            for num_k in ("tooling_b_cny", "validation_c_cny", "lead_time_months"):
                if idea.get(num_k) is not None:
                    nv = float(idea[num_k])
                    if nv < 0:
                        raise ValueError(f"P3_NEGATIVE_INVESTMENT: {iid}.{num_k}={nv} 不得为负")
                    idea[num_k] = round(nv, 4)
            curr = str(idea.get("currency", "CNY") or "CNY").strip().upper()
            if curr not in ALLOWED_CURRENCIES:
                raise ValueError(f"UNSUPPORTED_CURRENCY: {iid}.currency={curr!r} 非法，须属 {sorted(ALLOWED_CURRENCIES)}")
            idea["currency"] = curr

            b_raw = float(idea.get("tooling_b_cny") or idea.get("tooling_b_usd") or 0.0)
            c_raw = float(idea.get("validation_c_cny") or idea.get("validation_c_usd") or 0.0)
            has_pos_bc = (b_raw + c_raw) > 0.0
            bc_grade = str(idea.get("bc_cost_grade", "") or "").strip().upper()
            bc_source = str(idea.get("bc_cost_source", "") or "").strip()
            if not bc_grade:
                raise ValueError(
                    f"MISSING_BC_PROVENANCE: {iid} 缺少必填字段 bc_cost_grade "
                    f"(必须显式声明: {sorted(ALLOWED_BC_GRADES)})"
                )
            if not bc_source:
                raise ValueError(
                    f"MISSING_BC_PROVENANCE: {iid} 缺少必填字段 bc_cost_source（必须显式写明报价单号/工程类比依据/零投资工艺依据）"
                )
            if bc_grade not in ALLOWED_BC_GRADES:
                raise ValueError(f"BC_PROVENANCE_ERROR: {iid}.bc_cost_grade={bc_grade!r} 非法，须属 {sorted(ALLOWED_BC_GRADES)}")
            if bc_grade == "QUOTED_VENDOR":
                if not BC_QUOTE_SOURCE_RE.match(bc_source):
                    raise ValueError(
                        f"BC_PROVENANCE_ERROR: {iid} 声明 QUOTED_VENDOR 正式报价，bc_cost_source={bc_source!r} "
                        "必须符合 (QUOTE|INPUT|CONTRACT|RESEARCH):..."
                    )
            elif bc_grade == "ZERO_INVESTMENT":
                if has_pos_bc:
                    raise ValueError(f"BC_PROVENANCE_ERROR: {iid} B+C={b_raw + c_raw:.2f} > 0，不得标为 ZERO_INVESTMENT")
            idea["bc_cost_grade"] = bc_grade
            idea["bc_cost_source"] = bc_source

            sav = float(idea["estimated_saving_pct"])

            # Deterministic CALC: AST arithmetic verification
            calc_res = evaluate_calc_derivation(idea["saving_derivation"], p1, snapshot, t_parts)
            calc_val = calc_res["value"]
            target_ci_cap = calc_res["target_ci_cap"]
            if sav > 0:
                if calc_val <= 0:
                    raise ValueError(
                        f"CALC_MISMATCH: {iid} 填报正降本 {sav:.4%} 但算式机算结果非正 ({calc_val:.4%})"
                    )
                tol = max(0.05 * abs(calc_val), 0.0015)
                if abs(sav - calc_val) > tol:
                    raise ValueError(
                        f"CALC_MISMATCH: {iid} 填报 {sav:.4%} 与算式机算 {calc_val:.4%} 偏差超限 (容差 {tol:.4%})"
                    )
                if sav > target_ci_cap + 1e-6:
                    raise ValueError(
                        f"CALC_EXCEEDS_PART_CI: {iid} 填报降幅 {sav:.4%} 超过目标零件总成本占比上限 {target_ci_cap:.4%}"
                    )
                idea["saving_direction"] = "POSITIVE"
            else:
                if calc_val > 0.0015:
                    raise ValueError(
                        f"CALC_MISMATCH: {iid} 填报非正降本 {sav:.4%} 与算式机算正值 {calc_val:.4%} 矛盾"
                    )
                idea["saving_direction"] = "NON_POSITIVE"

            idea["calc_verified_value"] = round(calc_val, 6)
            idea["calc_rel_error"] = round(abs(sav - calc_val) / max(abs(calc_val), 1e-6), 6)
            idea["target_ci_cap"] = round(target_ci_cap, 6)

            # PROTECT (VI > 1.25) channel hard lock
            idea["source_p2_channels"] = [
                fn_channel_map.get(f, "HARMFUL" if f in harmful_set else "UNKNOWN")
                for f in t_fns
            ]
            non_harmful_fns = [f for f in t_fns if f not in harmful_set]
            if (
                (norm_src_ch == "PROTECT" or (non_harmful_fns and all(fn_channel_map.get(f) == "PROTECT" for f in non_harmful_fns)))
                and sav > 0
                and not is_redline_fixture
            ):
                act = idea.get("action_type")
                if act not in ALLOWED_PROTECT_ACTIONS:
                    raise ValueError(
                        f"PROTECT_VIOLATION: {iid} 仅针对高价值保护通道 PROTECT({non_harmful_fns})，"
                        f"必须声明合法 action_type∈{sorted(ALLOWED_PROTECT_ACTIONS)}，实得 {act!r}"
                    )
                if PROTECT_DEGRADE_RE.search(str(idea.get("description", ""))):
                    raise ValueError(
                        f"PROTECT_VIOLATION: {iid} 严禁对 PROTECT 高价值通道削减性能/防护规格"
                    )
                if not str(idea.get("functional_equivalence_proof", "") or "").strip():
                    raise ValueError(
                        f"PROTECT_VIOLATION: {iid} 针对 PROTECT 高价值通道必须声明 functional_equivalence_proof 等效安全证明"
                    )

            ys = set(idea.get("yellow_signs", []))
            ys.add("YS_NO_CAL_CLOSED")
            if p1["cost_mode"] == "COST_L3":
                ys.add("YS_NO_ACTUAL_COST_CI_ONLY")
            if code == "P3-3" and not has_teardown:
                ys.add("YS_NO_TEARDOWN_TRUTH")
            if has_pos_bc and bc_grade != "QUOTED_VENDOR":
                ys.add("YS_ESTIMATED_BC_INVESTMENT")
            idea["yellow_signs"] = sorted(ys)

            max_sav = max(max_sav, sav)
            all_ideas.append(idea)

        pages_out[fname] = {
            "generated_at": _now_iso(),
            "page_code": code,
            "status": "ACTIVE",
            "method_name": page.get("method_name", default_label),
            "ammo_pack": page["ammo_pack"],
            "reasoning_matrix": page["reasoning_matrix"],
            "has_physical_teardown_report": has_teardown,
            "teardown_source_ref": teardown_ref,
            "ideas": ideas,
        }
        method_stats.append({
            "page_code": code,
            "status": "ACTIVE",
            "method_name": page.get("method_name", default_label),
            "idea_count": len(ideas),
            "l2_arch_count": l2_cnt,
            "l3_part_count": l3_cnt,
            "max_saving_pct": round(max_sav, 4),
            "targets_covered": sorted({fn for it in ideas for fn in it.get("target_fn_ids", [])}),
        })

    # Adaptive independent-cluster target coverage verification
    if len(waived_pages) > MAX_WAIVED_PAGES:
        raise ValueError(
            f"P3_EXCESSIVE_WAIVERS: P3 豁免方法论页数量={len(waived_pages)} 超过上限 {MAX_WAIVED_PAGES} 页"
        )
    required_targets = [
        d["fn_id"] for d in p2c["function_diagnosis"] if d["channel"] in ("LV-A", "LV-B", "ELIM")
    ] + list(p2a.get("harmful_ids", []))
    target_waivers = inp.get("target_waivers", {})
    leaf_count = len(p0.get("target_group", {}).get("leaf_parts", []))

    if active_page_cnt == 0 and any(t not in target_waivers for t in required_targets):
        raise ValueError("P3 至少须有 1 个 ACTIVE 方法论页（除非全部靶点均已提供有效 target_waivers）")

    coverage: Dict[str, int] = {}
    cluster_coverage: Dict[str, int] = {}
    missing_cov: List[str] = []
    for tgt in required_targets:
        matching_ideas = [it for it in all_ideas if tgt in it.get("target_fn_ids", [])]
        coverage[tgt] = len(matching_ideas)
        clusters = {
            normalize_mutex_cluster_key(it)
            for it in matching_ideas
            if not it.get("stage1_redline_test_fixture")
        }
        cluster_coverage[tgt] = len(clusters)
        min_req = 1 if (leaf_count <= 8 or tgt in elim_set) else 2
        if len(clusters) < min_req:
            tw = target_waivers.get(tgt)
            if tw and tw.get("status") == "NO_VIABLE_SOLUTION_WAIVER" and len(str(tw.get("reason", "")).strip()) >= 10:
                continue
            missing_cov.append(f"{tgt}({len(clusters)}独立簇<{min_req})")

    if missing_cov:
        raise ValueError(f"P3-6 独立簇靶点覆盖度不达标: {missing_cov}")

    part_mult_summary = compute_multiplicative_part_savings(all_ideas, p1, snapshot)

    p36 = {
        "generated_at": _now_iso(),
        "assembly_part_no": p1["assembly_part_no"],
        "leaf_count": leaf_count,
        "total_ideas": len(all_ideas),
        "dropped_in_divergence": 0,
        "l2_arch_total": sum(m["l2_arch_count"] for m in method_stats),
        "l3_part_total": sum(m["l3_part_count"] for m in method_stats),
        "waived_pages": waived_pages,
        "method_stats": method_stats,
        "required_targets": required_targets,
        "target_coverage": coverage,
        "target_cluster_coverage": cluster_coverage,
        "target_waivers": target_waivers,
        "part_level_multiplicative_summary": part_mult_summary,
        "ideas": all_ideas,
        "evidence_source": "SOP:ref-p36-convergence-and-dedup#1-3",
    }
    return {"pages": pages_out, "p36": p36}


def write_p36_md(out_path: str, p36: Dict[str, Any]) -> None:
    lines = [
        f"# P3-6 多维创意收敛总池 — `{p36['assembly_part_no']}`",
        "",
        f"- **发散期总数**：`{p36['total_ideas']}` 条（发散期淘汰数：`{p36['dropped_in_divergence']}`）",
        f"- **层级分布**：`L2跨组件架构级 = {p36['l2_arch_total']}` 条 ｜ `L3穿透单件级 = {p36['l3_part_total']}` 条",
        f"- **低价值/冗余/有害靶点独立簇覆盖**：`{p36.get('target_cluster_coverage', p36['target_coverage'])}`",
    ]
    if p36.get("waived_pages"):
        lines.append(f"- **方法页适用性豁免 (`APPLICABILITY_WAIVER`)**：`{[w['page_code'] for w in p36['waived_pages']]}`")
    lines.extend([
        "",
        "## 各方法论产出统计",
        "| 方法论页 | 状态 | 创意数 | L2架构级 | L3单件级 | 最高预估降幅% | 覆盖靶点/豁免说明 |",
        "|---|---|---|---|---|---|---|",
    ])
    for m in p36["method_stats"]:
        st = m.get("status", "ACTIVE")
        cov_txt = f"WAIVED: {m.get('waiver_reason','')}" if st == "WAIVED" else f"`{', '.join(m['targets_covered'])}`"
        lines.append(
            f"| {m['method_name']} | `{st}` | {m['idea_count']} | {m['l2_arch_count']} | {m['l3_part_count']} | "
            f"{m['max_saving_pct']*100:.1f}% | {cov_txt} |"
        )
    lines.extend([
        "",
        f"## {p36['total_ideas']} 条创意全量总池（含四级血缘、同源聚类与降幅溯源）",
        "| idea_id | 来源方法论 | 优化层级 | P2通道 | 靶点 | 目标BOM件 | 预估降幅 | 伴随增本对冲 | 同源簇 | 来源溯源 | 黄签 |",
        "|---|---|---|---|---|---|---|---|---|---|---|",
    ])
    for it in p36["ideas"]:
        lines.append(
            f"| `{it['idea_id']}` | {it['source_method']} | {it['optimization_level']} | `{it.get('source_p2_channel','-')}` | "
            f"`{','.join(it['target_fn_ids'])}` | `{','.join(it['target_part_nos'])}` | "
            f"{it['estimated_saving_pct']*100:.1f}% | {it.get('offsetting_cost_risk','-')} | `{it.get('overlap_cluster_id','-')}` | "
            f"`{it['evidence_source']}` | `{','.join(it['yellow_signs'])}` |"
        )
    if p36.get("part_level_multiplicative_summary"):
        lines.extend([
            "",
            "## 同零件多方案乘法衰减净降幅汇总 (防线性累加破百)",
            "| 件号 | CI_part | 独立簇数 | 线性累加% | 乘法衰减净降幅% | 折算总成净降幅% |",
            "|---|---|---|---|---|---|",
        ])
        for ps in p36["part_level_multiplicative_summary"]:
            lines.append(
                f"| `{ps['part_no']}` | {ps['ci_part']*100:.2f}% | {ps['cluster_count']} | "
                f"{ps['linear_part_saving_pct']*100:.2f}% | {ps['net_part_saving_pct']*100:.2f}% | {ps['net_assembly_saving_pct']*100:.2f}% |"
            )
    with open(out_path, "w", encoding="utf-8") as fp:
        fp.write("\n".join(lines) + "\n")


def main() -> int:
    parser = argparse.ArgumentParser(description="VAVE P3 innovation aggregator")
    parser.add_argument("--run-dir", required=True)
    parser.add_argument("--p3-input", required=True)
    parser.add_argument("--allow-redline-fixtures", action="store_true", help="Allow redline test fixtures in P3 pool (for testing only)")
    args = parser.parse_args()

    p3_dir = os.path.join(args.run_dir, "P3")
    os.makedirs(p3_dir, exist_ok=True)
    try:
        res = run_p3(args.run_dir, args.p3_input, allow_redline_fixtures=args.allow_redline_fixtures)
    except Exception as exc:
        print(f"BLOCKED/ERROR: {exc}")
        return 2

    for fname, content in res["pages"].items():
        with open(os.path.join(p3_dir, fname), "w", encoding="utf-8") as fp:
            json.dump(content, fp, ensure_ascii=False, indent=2)
    with open(os.path.join(p3_dir, "p3_6_convergence_pool.json"), "w", encoding="utf-8") as fp:
        json.dump(res["p36"], fp, ensure_ascii=False, indent=2)
    write_p36_md(os.path.join(p3_dir, "p3_6_convergence_pool.md"), res["p36"])
    print(f"PASS: P3 converged {res['p36']['total_ideas']} ideas (L2={res['p36']['l2_arch_total']}, L3={res['p36']['l3_part_total']}).")
    return 0


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
