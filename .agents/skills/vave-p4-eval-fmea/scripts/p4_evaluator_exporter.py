# -*- coding: utf-8 -*-
"""
P4 两阶段方案评价（BASELINE=3.00 对照 + Stage1 安全红线硬拦截 + FAST-FMEA 合并导出）与终版隔离导出器。
- 过程全量记录（含 REJECT / DROP 行及 final_manifest.json）存至 outputs/audit_trail/<run_id>/P4/
- 终版交付（outputs/final/YYYYMMDD_<零部件名称>_v<X.Y>.(xlsx|md)）仅输出建议入围降本提案，
  合并 §A 评价矩阵 + 完整 BOM 组件层级路径 (L1→L2→L3→...) + §B 关联 FAST-FMEA 风险控制字段，
  彻底排除 REJECT 与 DROP 淘汰项，严禁混入过程杂件。
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
from datetime import datetime, timezone
from typing import Any, Callable, Dict, List, Optional, Set, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

QA_SCRIPT_DIR = os.path.abspath(
    os.path.join(os.path.dirname(__file__), "..", "..", "vave-qa-gatekeeper", "scripts")
)
P5_SCRIPT_DIR = os.path.abspath(
    os.path.join(os.path.dirname(__file__), "..", "..", "vave-p5-roi-decision", "scripts")
)
for _d in (QA_SCRIPT_DIR, P5_SCRIPT_DIR):
    if _d not in sys.path:
        sys.path.insert(0, _d)
from contamination_guard import verify_run_path_isolation, verify_upstream_gate_integrity
from p5_roi_decision import (
    DEFAULT_FX_USD_CNY,
    TRACK_A_MODES,
    _compute_payback,
    _resolve_proposal_portfolio,
    compute_multiplicative_savings,
)

FROZEN_WEIGHTS = [0.30, 0.25, 0.20, 0.15, 0.10]  # 降本30%, 风控25%, 投资20%, 周期15%, DFMA10%
FINAL_FILE_RE = re.compile(r"^\d{8}_[^\\/:*?\"<>|]+_v\d+\.\d+\.(xlsx|md)$")
PROP_CODE_TOKEN_RE = re.compile(r"PROP-[A-Za-z0-9]+(?:/[A-Za-z0-9]+)*")
SUMMARY_SHEET_NAME = "降本提案汇总（人审页）"
TRACE_SHEET_NAME = "全量过程与证据溯源页"
FINAL_SHEET_NAME = TRACE_SHEET_NAME
LEDGER_SHEET_NAME = TRACE_SHEET_NAME

SUMMARY_HEADERS = [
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

USD_TOKEN_RE = re.compile(
    r"(?<!原)(?<![A-Za-z0-9_])(?:USD\s*\$?\s*|US\$\s*|\$)\s*(\d+(?:,\d{3})*(?:\.\d+)?)(?:\s*\*\s*\d+(?:\.\d+)?)?",
    re.I,
)


def normalize_currency_to_cny(text: Any, fx_usd_cny: float = DEFAULT_FX_USD_CNY) -> str:
    """将文本中的美元金额及内联汇率乘式统一换算为 CNY 并保留原币种注释，幂等且避免残留 *6.7695。"""
    raw_text = str(text if text is not None else "")
    if not raw_text or ("$" not in raw_text and "USD" not in raw_text.upper()):
        return raw_text

    def _repl(m: re.Match) -> str:
        raw_num = m.group(1)
        val_usd = float(raw_num.replace(",", ""))
        val_cny = round(val_usd * fx_usd_cny, 2)
        return f"¥{val_cny:.2f} (原${raw_num}@{fx_usd_cny:.4f})"

    return USD_TOKEN_RE.sub(_repl, raw_text)

THIN_BORDER = Border(
    left=Side(style="thin", color="BFBFBF"),
    right=Side(style="thin", color="BFBFBF"),
    top=Side(style="thin", color="BFBFBF"),
    bottom=Side(style="thin", color="BFBFBF"),
)


def _now_iso() -> str:
    return datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")


def sanitize_component_name(name: str, fallback: str = "VAVE_Assembly") -> str:
    """清理/过滤文件名非法字符，保持中文与标准字母数字可读。"""
    def _clean(raw: str) -> str:
        s = re.sub(r'[\\/:*?"<>|\x00-\x1f]+', "_", str(raw or "").strip())
        s = re.sub(r"\s+", "_", s)
        s = re.sub(r"_+", "_", s)
        return s.strip("_.")

    cleaned = _clean(name)
    if cleaned:
        return cleaned
    fb = _clean(fallback)
    return fb or "VAVE_Assembly"


def resolve_versioned_stem(
    final_dir: str,
    component_name: str,
    assembly_part_no: str,
    date_str: Optional[str] = None,
) -> Tuple[str, str, str]:
    """
    解析标准化文件名词干：YYYYMMDD_<零部件名称>_v<X.Y>
    同日同零部件重复生成时自动递增版本号（v1.0 -> v1.1）。
    返回 (stem, version, safe_name)。
    """
    today = date_str or datetime.now().strftime("%Y%m%d")
    safe_name = sanitize_component_name(component_name, fallback=assembly_part_no)
    pat = re.compile(rf"^{re.escape(today)}_{re.escape(safe_name)}_v(\d+)\.(\d+)\.(xlsx|md)$")
    versions: List[Tuple[int, int]] = []
    if os.path.isdir(final_dir):
        for fname in os.listdir(final_dir):
            m = pat.match(fname)
            if m:
                versions.append((int(m.group(1)), int(m.group(2))))
    if not versions:
        ver = "v1.0"
    else:
        max_maj, max_min = max(versions)
        ver = f"v{max_maj}.{max_min + 1}"
    return f"{today}_{safe_name}_{ver}", ver, safe_name


def build_bom_hierarchy_resolver(snapshot: Dict[str, Any], p1: Dict[str, Any]) -> Callable[[str], str]:
    """
    从 P0/input_snapshot.json 与 P1/p1_cost_baseline.json 构建完整 BOM 树递归解析器。
    严格溯源真实父子链（支持 L1 至任意深度 Ln），严禁编造任何节点。
    """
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


def format_component_paths_cell(paths: List[str]) -> str:
    if len(paths) == 1:
        return paths[0]
    return "\n".join(f"{idx}) {p}" for idx, p in enumerate(paths, start=1))


def parse_proposal_codes(expr: str) -> List[str]:
    """解析提案归属编码，支持 PROP-01、PROP-02/05、PROP-B1/B3 及自然语言包裹文本。"""
    text = str(expr or "").strip()
    if not text:
        return []
    codes: List[str] = []
    seen: Set[str] = set()
    for token in PROP_CODE_TOKEN_RE.findall(text):
        parts = token.split("/")
        for p in parts:
            norm = p if p.startswith("PROP-") else f"PROP-{p}"
            if norm not in seen:
                seen.add(norm)
                codes.append(norm)
    return codes


def extract_proposal_code(final_decision: str, proposal_group: str) -> str:
    codes = parse_proposal_codes(final_decision)
    if codes:
        return codes[0]
    codes = parse_proposal_codes(proposal_group)
    if codes:
        return codes[0]
    return "PROP-UNASSIGNED"


def is_shortlisted(
    row: Dict[str, Any],
    valid_yes_props: Optional[Set[str]] = None,
) -> bool:
    """仅保留 Stage1 PASS 且满足门槛的 YES(>=3.50) 或锚定有效主提案的 MERGE(>=3.00)，100% 剔除暂缓/淘汰/REJECT/DROP。"""
    if row.get("stage1_gate") != "PASS":
        return False
    dec_raw = str(row.get("final_decision", "")).strip()
    dec = dec_raw.upper()
    if any(tok in dec for tok in ("REJECT", "DROP")) or any(tok in dec_raw for tok in ("淘汰", "暂缓")):
        return False
    w_score = float(row.get("weighted_score", 0.0))
    if dec.startswith("YES"):
        return w_score >= 3.50
    if dec.startswith("MERGE"):
        if w_score < 3.00:
            return False
        if valid_yes_props is not None:
            return row.get("proposal_code", "PROP-UNASSIGNED") in valid_yes_props
        return True
    return False


def link_fmeas_for_idea(row: Dict[str, Any], fmea_rows: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """根据显式 linked_idea_ids 主键、或同提案+零件/功能交集精准关联 FAST-FMEA，严禁盲绑/跨件错绑。"""
    iid = str(row.get("idea_id", "")).strip()
    pcode = row.get("proposal_code", "")
    fn_set = set(row.get("target_fn_ids", []))
    part_set = set(row.get("target_part_nos", []))

    def matches_fn_or_part(fm: Dict[str, Any]) -> bool:
        fm_fns = {x.strip() for x in str(fm.get("fn_id", "")).split("/") if x.strip()}
        if fn_set & fm_fns:
            return True
        carrier = str(fm.get("carrier", ""))
        for tp in part_set:
            if not tp:
                continue
            if re.search(rf"(?<![A-Za-z0-9_\-]){re.escape(tp)}(?![A-Za-z0-9_\-])", carrier) or tp in carrier:
                return True
        return False

    explicit = [fm for fm in fmea_rows if iid and iid in (fm.get("linked_idea_ids") or [])]
    if explicit:
        return explicit

    prop_fmeas = [fm for fm in fmea_rows if pcode and pcode in parse_proposal_codes(fm.get("related_proposal", ""))]
    narrowed = [fm for fm in prop_fmeas if matches_fn_or_part(fm)]
    if narrowed:
        return narrowed

    fallback = [fm for fm in fmea_rows if matches_fn_or_part(fm)]
    if fallback:
        return fallback

    raise ValueError(
        f"FMEA_LINK_MISMATCH: 入围创意 {iid} (提案={pcode}, 功能={sorted(fn_set)}, 件号={sorted(part_set)}) "
        "无法精准匹配任何上游 FAST-FMEA 风险项，严禁跨件错绑或编造！"
    )


def extract_why_min_s(why_chain: str) -> Optional[int]:
    """从 P2d / FMEA Why 失效链中提取 S=<num> 严重度下限。"""
    nums = [int(m) for m in re.findall(r"S\s*=\s*(\d+)", str(why_chain or ""), re.I)]
    return max(nums) if nums else None


def compute_aiag_vda_ap(s_val: int, o_val: int, d_val: int) -> str:
    """纯粹按 AIAG-VDA 2019 DFMEA 官方 Action Priority (H/M/L) 查表，不受 RPN>=70 污染。"""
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


def compute_safety_policy_gate(s_val: int, o_val: int) -> str:
    """企标安全加严门禁轨：高致命后果 (S>=9 且 O>=2) 强制亮灯强控。"""
    return "SAFETY-HOLD(企标强控:S>=9&O>=2)" if (s_val >= 9 and o_val >= 2) else "—"


def compute_effective_gate_level(ap_level: str, safety_policy_gate: str) -> str:
    return "H" if (ap_level == "H" or safety_policy_gate != "—") else ap_level


def format_fmea_gate(ap_level: str, safety_policy_gate: str = "—", rpn: int = 0) -> str:
    base = {
        "H": "官方AP-H(高风险重点控)",
        "M": "官方AP-M(中风险可控)",
        "L": "官方AP-L(低风险常规控)",
    }.get(ap_level, "官方AP-M(中风险可控)")
    if safety_policy_gate != "—":
        return f"官方AP-{ap_level}｜企标强控(S≥9&O≥2)"
    if rpn >= 70 and ap_level != "H":
        return f"{base}[RPN参考≥70]"
    return base


def evaluate_stage1_redline(
    idea: Dict[str, Any],
    safety_parts: Set[str],
    context_redlines: str,
) -> Tuple[str, str]:
    """
    确定性 Stage 1 跨品类安全/法规/电气/热失控/冻结硬点红线检查引擎（支持中英双语与结构化布尔标记）。
    返回 ("REJECT", reason) 或 ("PASS", "—")
    """
    if idea.get("stage1_override") == "REJECT":
        return "REJECT", idea.get("stage1_override_reason") or "命中显式安全/法规硬红线拦截(R-EXP-01)"

    desc = " ".join([
        str(idea.get("summary", "")),
        str(idea.get("description", "")),
        str(idea.get("risk_and_validation", "")),
    ])
    t_parts = set(idea.get("target_part_nos", []))

    hits_safety_part = bool(t_parts & safety_parts) or idea.get("involves_safety_part", False)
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
    if idea.get("uncompensated_safety_thinning") is True:
        return "REJECT", f"违反安全法规件零无补偿削弱红线(R-SAF-01): 涉及安全件 {sorted(t_parts & safety_parts)}"
    cae_or_proof = bool(
        idea.get("structural_equivalence_proof")
        or re.search(
            r"(CAE|FEA|仿真|刚度校核|疲劳校核|台架验证|结构校核|等效截面计算|stiffness\s+match|fe\s+analysis)",
            desc,
            re.I,
        )
    )
    if hits_safety_part and (explicit_unsafe_thin or (thinning_hit and not non_load_only and not (has_comp and cae_or_proof))):
        return "REJECT", f"违反安全法规件零无补偿削弱红线(R-SAF-01): 涉及安全件 {sorted(t_parts & safety_parts)}（须具备实质等刚度补强与CAE/校核证明）"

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

    # Dynamic redline code match from context card (CN + EN)
    for std_code in re.findall(r"(?:GB/T|GB|ECE|FMVSS|ISO|CISPR|UL|SAE|QC/T)\s*[A-Z0-9\-]*\d+", context_redlines or "", re.I):
        compact = re.sub(r"\s+", r"\\s*", re.escape(std_code.strip()))
        if re.search(rf"(?:跳过|违反|取消|放弃|skip|waive|bypass|violate|omit|remove|cancel|drop)\s*{compact}", desc, re.I):
            return "REJECT", f"违反上下文卡指定强制标准({std_code}): {context_redlines}"

    return "PASS", "—"


def _expected_cost_score_band(saving_pct: float) -> int:
    """对照 SOP-E3#2.1 降本幅度五维锚点换算客观分档 (1..5)。"""
    if saving_pct < 0.01:
        return 1
    if saving_pct < 0.02:
        return 2
    if saving_pct < 0.035:
        return 3
    if saving_pct < 0.05:
        return 4
    return 5


def _expected_investment_score_band(
    b_cny: float,
    c_cny: float,
    saving_pct: float,
    cost_mode: str,
    baseline_unit_cost_cny: Optional[float],
    annual_volume_q: float,
    max_payback_months: float,
) -> Optional[int]:
    """按 Track A 动态单方案回收期占比或零投资分档换算客观投资分 (1..5)。"""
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


def _expected_leadtime_score_band(lt_months: float) -> int:
    """对照 SOP-E3#2.1 周期维度客观分档 (1..5)。"""
    if lt_months <= 1.5:
        return 5
    if lt_months <= 3.0:
        return 4
    if lt_months <= 6.0:
        return 3
    if lt_months <= 9.0:
        return 2
    return 1


def validate_scoring_anchors(
    row: Dict[str, Any],
    idea: Dict[str, Any],
    matched_fmeas: List[Dict[str, Any]],
    cost_mode: str = "COST_L3",
    baseline_unit_cost_cny: Optional[float] = None,
    annual_volume_q: float = 0.0,
    max_payback_months: float = 12.0,
) -> None:
    """
    收紧版五维客观评分锚点防虚高校验 (V3-T05):
    1) 降本得分与 SOP-E3 档位差 <=1 档；
    2) 关联未实测高危 FMEA (S>=9 或 AP=H 或 企标强控-H 且含 YS_NO_TEST_TRUTH) 时，风控得分严禁 >=4/5；
    3) 投资维度按 Track A 单项静态回收期或 Track B 零投入边界校核 (差<=1 档)；
    4) 周期维度按 lead_time_months 分档校核 (差<=1 档)；
    5) DFMA 维度若新增工序/零件却无少件合并依据，严禁打满分 5/5。
    """
    iid = row["idea_id"]
    scores = row["scores"]
    sav = float(idea.get("estimated_saving_pct", 0.0) or 0.0)
    exp_cost = _expected_cost_score_band(sav)
    if (sav <= 0.0 and scores[0] >= 4) or abs(scores[0] - exp_cost) > 1:
        raise ValueError(
            f"SCORE_ANCHOR_VIOLATION: {iid} 降本维度打分={scores[0]} 与 P3 实际降幅 {sav*100:.2f}% "
            f"(SOP-E3#2.1参考分={exp_cost}) 偏差超 ±1 档，严禁印象虚高打分！"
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
            f"SCORE_ANCHOR_VIOLATION: {iid} 关联未实测高危 FMEA {high_unverified} "
            f"(含 S>=9 / AP-H / 企标强控 且挂 YS_NO_TEST_TRUTH)，风控维度严禁打 {scores[1]}/5（上限 3/5）！"
        )

    b_cny = float(row.get("tooling_b_cny") or idea.get("tooling_b_cny") or 0.0)
    c_cny = float(row.get("validation_c_cny") or idea.get("validation_c_cny") or 0.0)
    exp_inv = _expected_investment_score_band(
        b_cny, c_cny, sav, cost_mode, baseline_unit_cost_cny, annual_volume_q, max_payback_months
    )
    if exp_inv is not None and abs(scores[2] - exp_inv) > 1:
        raise ValueError(
            f"SCORE_ANCHOR_VIOLATION: {iid} 投资维度打分={scores[2]} 与 B+C={b_cny+c_cny:,.0f} CNY "
            f"(参考分={exp_inv}) 偏差超 ±1 档！"
        )
    if exp_inv is None and (b_cny + c_cny) >= 500000 and scores[2] >= 5:
        raise ValueError(
            f"SCORE_ANCHOR_VIOLATION: {iid} B+C 投入高达 {b_cny+c_cny:,.0f} CNY (Track B 缺单价依据)，投资维度严禁打满分 5/5！"
        )

    lt_raw = idea.get("lead_time_months")
    if lt_raw is not None:
        exp_lt = _expected_leadtime_score_band(float(lt_raw))
        if abs(scores[3] - exp_lt) > 1:
            raise ValueError(
                f"SCORE_ANCHOR_VIOLATION: {iid} 周期维度打分={scores[3]} 与声明周期 {float(lt_raw):.1f} 月 "
                f"(参考分={exp_lt}) 偏差超 ±1 档！"
            )

    desc_txt = f"{row.get('summary', '')} {idea.get('description', '')}"
    if (
        re.search(r"(?:新增|增加)(?:[\w\-]*)(?:工序|步骤|零件|紧固件|热处理|工装步骤)", desc_txt)
        and not re.search(r"(?:合并|消除|取消|减少零件|一体化|少件化)", desc_txt)
        and scores[4] >= 5
    ):
        raise ValueError(
            f"SCORE_ANCHOR_VIOLATION: {iid} 方案涉及新增工序/零件且无少件合并，DFMA 维度严禁打满分 5/5！"
        )


def resolve_proposal_component_and_part_names(
    target_part_nos: List[str],
    snapshot: Dict[str, Any],
    p1: Dict[str, Any],
) -> Tuple[str, str]:
    """根据 P0 BOM 与 P1 成本行解析提案包对应的纯中文【组件/子总成名称】与【零部件名称】。"""
    bom_rows = snapshot.get("bom_rows", [])
    bom_by_no = {str(r.get("part_no", "")).strip(): r for r in bom_rows if str(r.get("part_no", "")).strip()}
    p1_by_no = {str(r.get("part_no", "")).strip(): r for r in p1.get("lines", []) if str(r.get("part_no", "")).strip()}
    assy_no = str(p1.get("assembly_part_no", "")).strip()
    assy_name = str(bom_by_no.get(assy_no, {}).get("part_name") or assy_no).strip()

    comp_names: List[str] = []
    part_names: List[str] = []
    for raw_tp in target_part_nos:
        tp = str(raw_tp or "").strip()
        if not tp:
            continue
        b_row = bom_by_no.get(tp)
        p1_row = p1_by_no.get(tp)
        p_name = ""
        c_name = ""
        if b_row:
            p_name = str(b_row.get("part_name") or tp).strip()
            lvl = int(b_row.get("bom_level") or 0)
            if lvl <= 2:
                c_name = assy_name
            else:
                cur = tp
                seen: Set[str] = set()
                while cur not in seen:
                    seen.add(cur)
                    node = bom_by_no.get(cur)
                    if not node:
                        break
                    nlvl = int(node.get("bom_level") or 0)
                    if nlvl == 2:
                        c_name = str(node.get("part_name") or cur).strip()
                        break
                    par = str(node.get("parent_part_no", "")).strip()
                    if not par or par in ("—", "-") or par not in bom_by_no:
                        break
                    cur = par
                if not c_name:
                    c_name = assy_name
        elif p1_row:
            p_name = str(p1_row.get("part_name") or tp).strip()
            l2_id = str(p1_row.get("l2_sub_id", "")).strip()
            if l2_id and l2_id in bom_by_no:
                c_name = str(bom_by_no[l2_id].get("part_name") or l2_id).strip()
            else:
                c_name = assy_name
        else:
            p_name = tp
            c_name = assy_name

        if c_name and c_name not in comp_names:
            comp_names.append(c_name)
        if p_name and p_name not in part_names:
            part_names.append(p_name)

    return "、".join(comp_names) or assy_name, "、".join(part_names) or assy_name


def _calc_row_height(texts: List[Any], widths: List[float], min_h: float = 24.0) -> float:
    max_lines = 1
    for txt, w in zip(texts, widths):
        s = str(txt if txt is not None else "")
        if not s:
            continue
        eff_chars = max(6, int(w * 0.85))
        lines = 0
        for para in s.splitlines():
            lines += max(1, (len(para) + eff_chars - 1) // eff_chars)
        if lines > max_lines:
            max_lines = lines
    return min(220.0, max(min_h, max_lines * 15.0 + 8.0))


def _build_p4_dual_track_preview(
    p0: Dict[str, Any],
    p1: Dict[str, Any],
    snapshot: Dict[str, Any],
    shortlisted_rows: List[Dict[str, Any]],
    ideas_by_id: Dict[str, Dict[str, Any]],
    fx_usd_cny: float,
    p5_roi_path: Optional[str] = None,
    run_dir: Optional[str] = None,
) -> Tuple[Dict[str, Any], Dict[str, str]]:
    """
    构造 Sheet 1 所需的提案包(PROP)聚合、MUTEX 消歧与双轨 ROI 摘要。
    若 P5/p5_roi_decision.json 已存在（或指定 --p5-roi），直接引用已落盘 P5 权威结果；否则使用同款逻辑预汇总。
    """
    loaded_p5: Optional[Dict[str, Any]] = None
    cand_p5 = p5_roi_path or (os.path.join(run_dir, "P5", "p5_roi_decision.json") if run_dir else None)
    if cand_p5 and os.path.isfile(cand_p5):
        with open(cand_p5, "r", encoding="utf-8") as fp:
            loaded_p5 = json.load(fp)

    if loaded_p5:
        prop_status_by_code: Dict[str, str] = {}
        for pr in loaded_p5.get("proposals", []):
            pr["offsetting_cost_risks"] = [
                normalize_currency_to_cny(rk, fx_usd_cny) for rk in pr.get("offsetting_cost_risks", [])
            ]
            mg = pr.get("mutex_group", "")
            st = pr.get("selection_status", "PRIMARY_SELECTED")
            if mg:
                prop_status_by_code[pr["proposal_code"]] = (
                    f"{mg}(主推)" if st == "PRIMARY_SELECTED" else f"{mg}(HOLD备选)"
                )
            else:
                prop_status_by_code[pr["proposal_code"]] = "独立(主推)"
        loaded_p5["source_stage"] = "P5_SYNCED"
        return loaded_p5, prop_status_by_code

    proposals, mutex_res, primary_ideas = _resolve_proposal_portfolio(
        shortlisted=shortlisted_rows,
        ideas_by_id=ideas_by_id,
        p1=p1,
        snapshot=snapshot,
        p5_inp={},
        fx_usd_cny=fx_usd_cny,
    )
    net_sav, lin_sav, _ = compute_multiplicative_savings(primary_ideas, p1, snapshot)
    primary_props = [p for p in proposals if p["included_in_portfolio"]]
    backup_props = [p for p in proposals if not p["included_in_portfolio"]]
    b_tot = round(sum(p["tooling_b_cny"] for p in primary_props), 2)
    c_tot = round(sum(p["validation_c_cny"] for p in primary_props), 2)
    inv_bc = round(b_tot + c_tot, 2)
    pos_grades = {p.get("bc_cost_grade", "ESTIMATED_ENGINEERING") for p in primary_props if p.get("total_bc_cny", 0.0) > 0}
    if not pos_grades:
        bc_grade_summary = "ZERO_INVESTMENT"
    elif pos_grades == {"QUOTED_VENDOR"}:
        bc_grade_summary = "QUOTED_VENDOR"
    elif "QUOTED_VENDOR" in pos_grades:
        bc_grade_summary = "MIXED_QUOTED_ESTIMATED"
    else:
        bc_grade_summary = "ESTIMATED_ENGINEERING"

    ctx = p0.get("context", {})
    q_vol = float(ctx.get("annual_volume_q", 0.0) or 0.0)
    life_l = float(ctx.get("remaining_life_l", 0.0) or 0.0)
    target_rate = float(ctx.get("target_saving_rate", 0.0) or 0.0)
    max_pb = float(ctx.get("max_payback_months", 0.0) or 0.0)
    cost_mode = str(p1.get("cost_mode", "COST_L3")).strip()

    if cost_mode in TRACK_A_MODES:
        base_cost = p1.get("total_anchor_cny") or p1.get("est_index_sum")
        unit_sav = round(float(base_cost) * net_sav, 4) if base_cost is not None else None
        ann_sav = round(unit_sav * q_vol, 2) if unit_sav is not None else None
        life_sav = round(ann_sav * life_l, 2) if ann_sav is not None else None
        payback = {
            "base_100pct": _compute_payback(inv_bc, ann_sav, 1.00),
            "conservative_85pct": _compute_payback(inv_bc, ann_sav, 0.85),
            "pessimistic_70pct": _compute_payback(inv_bc, ann_sav, 0.70),
        }
        p_breakeven = None
    else:
        base_cost = None
        unit_sav = None
        ann_sav = None
        life_sav = None
        payback = {"base_100pct": None, "conservative_85pct": None, "pessimistic_70pct": None}
        denom = net_sav * q_vol * (max_pb / 12.0)
        p_breakeven = round(inv_bc / denom, 2) if denom > 1e-12 else None

    prop_status_by_code = {}
    for pr in proposals:
        pr["offsetting_cost_risks"] = [
            normalize_currency_to_cny(rk, fx_usd_cny) for rk in pr.get("offsetting_cost_risks", [])
        ]
        mg = pr.get("mutex_group", "")
        st = pr.get("selection_status", "PRIMARY_SELECTED")
        if mg:
            prop_status_by_code[pr["proposal_code"]] = (
                f"{mg}(主推)" if st == "PRIMARY_SELECTED" else f"{mg}(HOLD备选)"
            )
        else:
            prop_status_by_code[pr["proposal_code"]] = "独立(主推)"

    summary_obj = {
        "source_stage": "P4_PREVIEW_PENDING_P5",
        "cost_mode": cost_mode,
        "roi_track": "TRACK_A_CNY_ANCHORED" if cost_mode in TRACK_A_MODES else "TRACK_B_COST_L3_NO_CNY_FABRICATION",
        "context_params": {
            "annual_volume_q": q_vol,
            "remaining_life_l": life_l,
            "target_saving_rate": target_rate,
            "max_payback_months": max_pb,
        },
        "proposals": proposals,
        "mutex_resolutions": mutex_res,
        "portfolio_metrics": {
            "primary_proposal_codes": [p["proposal_code"] for p in primary_props],
            "hold_backup_proposal_codes": [p["proposal_code"] for p in backup_props],
            "linear_sum_saving_pct": lin_sav,
            "portfolio_net_saving_pct": net_sav,
        },
        "account_a": {
            "baseline_unit_cost_cny": round(float(base_cost), 4) if base_cost is not None else None,
            "unit_saving_cny": unit_sav,
            "annual_saving_a_cny": ann_sav,
            "lifecycle_saving_a_cny": life_sav,
        },
        "account_bc": {
            "tooling_b_cny": b_tot,
            "validation_c_cny": c_tot,
            "total_investment_bc_cny": inv_bc,
            "bc_cost_grade_summary": bc_grade_summary,
        },
        "gate_03": {
            "host_home_post": str(p0.get("host_home_post", "CE") or "CE").strip().upper(),
            "status": "PENDING_P5",
            "independent_reviewer": None,
            "independent_reviewer_dept": None,
        },
        "decision": "PENDING_P5",
        "payback_months": payback,
        "breakeven_baseline_price_cny": p_breakeven,
    }
    return summary_obj, prop_status_by_code


def run_p4(
    run_dir: str,
    p4_input_path: str,
    final_dir: str,
    date_str: Optional[str] = None,
    fx_usd_cny: float = DEFAULT_FX_USD_CNY,
    p5_roi_path: Optional[str] = None,
) -> Dict[str, Any]:
    verify_run_path_isolation(run_dir, p4_input_path, "p4_input")
    verify_upstream_gate_integrity(run_dir, "P3")

    with open(os.path.join(run_dir, "P0", "input_snapshot.json"), "r", encoding="utf-8") as fp:
        snapshot = json.load(fp)
    with open(os.path.join(run_dir, "P0", "p0_inspection.json"), "r", encoding="utf-8") as fp:
        p0 = json.load(fp)
    with open(os.path.join(run_dir, "P1", "p1_cost_baseline.json"), "r", encoding="utf-8") as fp:
        p1 = json.load(fp)
    with open(os.path.join(run_dir, "P2", "p2c_value_matrix.json"), "r", encoding="utf-8") as fp:
        p2c = json.load(fp)
    with open(os.path.join(run_dir, "P2", "p2d_fast.json"), "r", encoding="utf-8") as fp:
        p2d = json.load(fp)
    with open(os.path.join(run_dir, "P3", "p3_6_convergence_pool.json"), "r", encoding="utf-8") as fp:
        p36 = json.load(fp)
    with open(p4_input_path, "r", encoding="utf-8") as fp:
        inp = json.load(fp)

    if inp.get("fx_usd_cny"):
        fx_usd_cny = float(inp["fx_usd_cny"])

    weights = inp.get("weights", FROZEN_WEIGHTS)
    if len(weights) != 5 or any(abs(float(w) - fw) > 1e-6 for w, fw in zip(weights, FROZEN_WEIGHTS)):
        raise ValueError(f"FROZEN_WEIGHTS_VIOLATION: 权重必须严格等于冻结标尺 {FROZEN_WEIGHTS}, 实得 {weights}")

    ctx = p0.get("context", {})
    annual_volume_q = float(ctx.get("annual_volume_q", 0.0) or 0.0)
    max_payback_months = float(ctx.get("max_payback_months", 12.0) or 12.0)

    def _uses_foreign_currency(obj: Any) -> bool:
        blob = json.dumps(obj, ensure_ascii=False) if not isinstance(obj, str) else obj
        return bool(USD_TOKEN_RE.search(blob)) or any(
            str(it.get("currency", "CNY") or "CNY").strip().upper() != "CNY"
            for it in p36.get("ideas", [])
        )

    fx_rate_assumed = _uses_foreign_currency({"p36": p36, "inp": inp}) and not bool(inp.get("fx_rate_verified"))

    l1_node = p0.get("target_group", {}).get("l1", {})
    component_name = str(l1_node.get("part_name") or p1["assembly_part_no"]).strip()
    resolve_bom_path = build_bom_hierarchy_resolver(snapshot, p1)
    baseline_bom_path = resolve_bom_path(p1["assembly_part_no"])

    safety_parts = {x["part_no"] for x in p1["lines"] if x.get("safety_reg_flag") == "Y"}
    context_redlines = p0["context"].get("mandatory_redlines", "")
    eval_inputs = {x["idea_id"]: x for x in inp["evaluations"]}
    ideas_by_id = {it["idea_id"]: it for it in p36["ideas"]}

    cost_mode = str(p1.get("cost_mode", "COST_L3")).strip()
    baseline_unit_cost_cny: Optional[float] = None
    if cost_mode in TRACK_A_MODES:
        raw_anchor = p1.get("total_anchor_cny") or p1.get("est_index_sum")
        baseline_unit_cost_cny = float(raw_anchor) if raw_anchor is not None else None

    baseline_row = {
        "proposal_code": "BASELINE",
        "idea_id": "BASELINE",
        "source_method": "现状设计",
        "summary": normalize_currency_to_cny(
            inp.get("baseline_summary", f"{p1['assembly_part_no']} 现状基线设计"), fx_usd_cny
        ),
        "stage1_gate": "BASE",
        "reject_reason": "—",
        "scores": [3, 3, 3, 3, 3],
        "weighted_score": 3.00,
        "delta_vs_baseline": 0.00,
        "system_rec": "现状基准",
        "final_decision": "BASELINE(对照)",
        "proposal_group": normalize_currency_to_cny(
            "所有新方案须通过 Stage1 硬门禁且建议入围 >= 3.50", fx_usd_cny
        ),
        "optimization_level": "—",
        "estimated_saving_pct": 0.0,
        "unit_saving_cny": 0.0 if baseline_unit_cost_cny is not None else None,
        "unit_saving_display": "0.00 (基准)" if baseline_unit_cost_cny is not None else "仅占比(COST_L3)",
        "mutex_status": "现状基准",
        "offsetting_cost_risk": "作为后续对比基准",
        "component_hierarchy_paths": [baseline_bom_path],
        "component_hierarchy_text": baseline_bom_path,
        "evidence_source": f"SOP:SOP-E3#2.1; INPUT:{p1['assembly_part_no']}",
        "yellow_signs": sorted(set(p1.get("yellow_signs", []) + p2c.get("yellow_signs", []))),
    }

    eval_rows: List[Dict[str, Any]] = []
    for idea in p36["ideas"]:
        iid = idea["idea_id"]
        if iid not in eval_inputs:
            raise ValueError(f"P4 遗漏了 P3-6 创意 {iid} 的评价输入")
        ev_in = eval_inputs[iid]
        merged_idea = dict(idea)
        merged_idea.update(ev_in)

        gate, reason = evaluate_stage1_redline(merged_idea, safety_parts, context_redlines)
        if gate == "REJECT":
            scores = [0, 0, 0, 0, 0]
            w_score = 0.0
            delta = -3.0
            sys_rec = "REJECT"
            final_dec = "REJECT (红线否决)"
        else:
            scores = [int(s) for s in ev_in["scores"]]
            if len(scores) != 5 or any(s < 1 or s > 5 for s in scores):
                raise ValueError(f"{iid} 评分必须为 1..5 五个整数: {scores}")
            w_score = round(sum(s * w for s, w in zip(scores, weights)), 4)
            delta = round(w_score - 3.0, 4)
            sys_rec = "建议入围" if w_score >= 3.50 else "暂缓/淘汰"
            final_dec = ev_in["final_decision"]

        # Deduplicate target_part_nos while preserving order and resolve full BOM paths
        uniq_parts: List[str] = []
        for tp in idea.get("target_part_nos", []):
            if tp not in uniq_parts:
                uniq_parts.append(tp)
        comp_paths = [resolve_bom_path(tp) for tp in uniq_parts]
        pcode = extract_proposal_code(final_dec, ev_in.get("proposal_group", ""))
        ys_set = set(idea.get("yellow_signs", [])) | set(ev_in.get("yellow_signs", [])) | {"YS_AI_PRELIMINARY_SCORE"}
        if fx_rate_assumed:
            ys_set.add("YS_FX_RATE_ASSUMED")
        ys = sorted(ys_set)
        sav_pct = float(idea.get("estimated_saving_pct", 0.0) or 0.0)
        u_sav = round(baseline_unit_cost_cny * sav_pct, 2) if baseline_unit_cost_cny is not None else None
        off_risk = normalize_currency_to_cny(
            ev_in.get("offsetting_cost_risk")
            or idea.get("offsetting_cost_risk")
            or "无显式增本风险(待量产复核)",
            fx_usd_cny,
        )

        eval_rows.append({
            "proposal_code": pcode,
            "idea_id": iid,
            "source_method": idea["source_method"],
            "summary": normalize_currency_to_cny(ev_in.get("summary") or idea["description"], fx_usd_cny),
            "target_part_nos": uniq_parts,
            "target_fn_ids": list(idea.get("target_fn_ids", [])),
            "optimization_level": idea["optimization_level"],
            "estimated_saving_pct": round(sav_pct, 6),
            "unit_saving_cny": u_sav,
            "unit_saving_display": u_sav if u_sav is not None else "仅占比(COST_L3禁编造CNY)",
            "saving_derivation": str(idea.get("saving_derivation", "") or ""),
            "overlap_cluster_id": idea.get("overlap_cluster_id", ""),
            "tooling_b_cny": round(float(idea.get("tooling_b_cny") or 0.0), 2),
            "validation_c_cny": round(float(idea.get("validation_c_cny") or 0.0), 2),
            "bc_cost_grade": str(idea.get("bc_cost_grade") or ("ESTIMATED_ENGINEERING" if (float(idea.get("tooling_b_cny") or 0.0) + float(idea.get("validation_c_cny") or 0.0)) > 0 else "ZERO_INVESTMENT")),
            "bc_cost_source": str(idea.get("bc_cost_source") or "工程类比预估（尚未取得供应商/试验室正式报价）"),
            "stage1_gate": gate,
            "reject_reason": normalize_currency_to_cny(reason, fx_usd_cny),
            "scores": scores,
            "weighted_score": w_score,
            "delta_vs_baseline": delta,
            "system_rec": sys_rec,
            "final_decision": normalize_currency_to_cny(final_dec, fx_usd_cny),
            "proposal_group": normalize_currency_to_cny(ev_in["proposal_group"], fx_usd_cny),
            "mutex_group": ev_in.get("mutex_group", ""),
            "offsetting_cost_risk": off_risk,
            "component_hierarchy_paths": comp_paths,
            "component_hierarchy_text": format_component_paths_cell(comp_paths),
            "evidence_source": f"{idea['evidence_source']}; SOP:SOP-E3#2.1",
            "yellow_signs": ys,
        })

    # Build FAST-FMEA baseline rows BEFORE objective scoring anchor check
    p2d_by_fn = {r["fn_id"]: r for r in p2d["routing"]}
    fmea_rows: List[Dict[str, Any]] = []
    for fm in inp["fmea_rows"]:
        s_val = int(fm["S"])
        o_val = int(fm["O"])
        d_val = int(fm["D"])
        rpn = s_val * o_val * d_val
        fn_tokens = [x.strip() for x in str(fm["fn_id"]).split("/") if x.strip()]
        p2d_why_parts = [
            p2d_by_fn[fk].get("fmea_s_chain", "")
            for fk in fn_tokens
            if fk in p2d_by_fn and p2d_by_fn[fk].get("fmea_s_chain")
        ]
        p2d_why = " | ".join(dict.fromkeys(p2d_why_parts))
        why_chain = fm.get("why_chain") or p2d_why or "引用P2d Why链"
        why_min_s = extract_why_min_s(f"{why_chain} ; {p2d_why}")
        if why_min_s is not None and s_val < why_min_s:
            raise ValueError(
                f"FMEA_S_DOWNGRADE: {fm['fmea_id']} ({fm['fn_id']}) 填报 S={s_val} "
                f"低于 P2d/Why链继承严重度 S={why_min_s}，严禁安全降级！"
            )

        ap_level = compute_aiag_vda_ap(s_val, o_val, d_val)
        safety_policy_gate = compute_safety_policy_gate(s_val, o_val)
        eff_gate = compute_effective_gate_level(ap_level, safety_policy_gate)
        rpn_alert = "RPN>=70" if rpn >= 70 else "—"
        has_test_ver = bool(fm.get("has_test_verification") is True and str(fm.get("test_verification_ref", "") or "").strip())
        ys_set = set(fm.get("yellow_signs", []) or [])
        if not has_test_ver:
            ys_set.add("YS_NO_TEST_TRUTH")
        ys = sorted(ys_set)
        if s_val >= 9 and "YS_NO_TEST_TRUTH" in ys and o_val <= 2 and d_val <= 2:
            raise ValueError(
                f"FMEA_OPTIMISTIC_OD_GUARD: {fm['fmea_id']} ({fm['fn_id']}) S={s_val}>=9 且无实测背书(YS_NO_TEST_TRUTH)，"
                f"禁止将 O={o_val}、D={d_val} 同时压低至 <=2 掩盖高风险！"
            )
        post_o = int(fm.get("post_O", o_val))
        post_d = int(fm.get("post_D", d_val))
        if "YS_NO_TEST_TRUTH" in ys and (post_o < o_val or post_d < d_val):
            raise ValueError(
                f"FMEA_UNVERIFIED_POST_DOWNGRADE: {fm['fmea_id']} 尚无实测背书(YS_NO_TEST_TRUTH)，"
                f"严禁将控制后 post_O={post_o}/post_D={post_d} 下调低于改善前 {o_val}/{d_val}！"
            )
        post_ap = compute_aiag_vda_ap(s_val, post_o, post_d)
        fmea_rows.append({
            "fmea_id": fm["fmea_id"],
            "fn_id": fm["fn_id"],
            "carrier": fm["carrier"],
            "linked_idea_ids": list(fm.get("linked_idea_ids") or []),
            "failure_mode": normalize_currency_to_cny(fm["failure_mode"], fx_usd_cny),
            "why_chain": normalize_currency_to_cny(why_chain, fx_usd_cny),
            "why_inherited_min_s": why_min_s,
            "failure_cause": normalize_currency_to_cny(fm["failure_cause"], fx_usd_cny),
            "S": s_val,
            "O": o_val,
            "D": d_val,
            "pre_sod": f"{s_val}/{o_val}/{d_val}",
            "pre_ap": ap_level,
            "post_S": s_val,
            "post_O": post_o,
            "post_D": post_d,
            "post_sod": f"{s_val}/{post_o}/{post_d}",
            "post_ap": post_ap,
            "rpn": rpn,
            "rpn_alert": rpn_alert,
            "ap_level": ap_level,
            "safety_policy_gate": safety_policy_gate,
            "effective_gate_level": eff_gate,
            "current_controls": normalize_currency_to_cny(fm["current_controls"], fx_usd_cny),
            "vave_risk_req": normalize_currency_to_cny(fm["vave_risk_req"], fx_usd_cny),
            "related_proposal": fm["related_proposal"],
            "yellow_sign": ",".join(ys),
            "gate": format_fmea_gate(ap_level, safety_policy_gate, rpn),
            "evidence_source": fm.get("evidence_source", "SOP:SOP-E3#2.2"),
        })

    # Enforce objective scoring anchors on all Stage 1 PASS rows BEFORE shortlisting
    for row in eval_rows:
        if row["stage1_gate"] != "PASS":
            continue
        idea_obj = ideas_by_id.get(row["idea_id"], {})
        matched_fms = link_fmeas_for_idea(row, fmea_rows)
        validate_scoring_anchors(
            row=row,
            idea=idea_obj,
            matched_fmeas=matched_fms,
            cost_mode=cost_mode,
            baseline_unit_cost_cny=baseline_unit_cost_cny,
            annual_volume_q=annual_volume_q,
            max_payback_months=max_payback_months,
        )

    # Two-pass shortlist gate: Pass 1 valid YES (>=3.50), Pass 2 anchored MERGE (>=3.00)
    valid_yes_props = {
        r["proposal_code"]
        for r in eval_rows
        if r["stage1_gate"] == "PASS"
        and str(r["final_decision"]).strip().upper().startswith("YES")
        and float(r["weighted_score"]) >= 3.50
        and r["proposal_code"] != "PROP-UNASSIGNED"
    }

    rejected_ids = [r["idea_id"] for r in eval_rows if r["stage1_gate"] == "REJECT"]
    dropped_ids: List[str] = []
    shortlisted_rows: List[Dict[str, Any]] = []
    for r in eval_rows:
        if r["stage1_gate"] != "PASS":
            continue
        if is_shortlisted(r, valid_yes_props):
            dec_up = str(r["final_decision"]).strip().upper()
            if dec_up.startswith("YES"):
                r["final_status_label"] = f"{r['final_decision']} (建议入围)"
            elif float(r["weighted_score"]) >= 3.50:
                r["final_status_label"] = f"{r['final_decision']} (入围并入)"
            else:
                r["final_status_label"] = f"{r['final_decision']} (协同并入→{r['proposal_code']})"
            shortlisted_rows.append(r)
        else:
            dec_up = str(r["final_decision"]).strip().upper()
            if dec_up.startswith("YES") and float(r["weighted_score"]) < 3.50:
                r["auto_drop_reason"] = f"YES 评分 {r['weighted_score']:.2f} < 3.50 自动淘汰"
                r["final_status_label"] = "DROP (<3.50自动淘汰)"
            elif dec_up.startswith("MERGE") and r["proposal_code"] not in valid_yes_props:
                r["auto_drop_reason"] = f"MERGE 归属 {r['proposal_code']} 无有效 YES(>=3.50) 主提案锚点"
                r["final_status_label"] = "DROP (无主提案锚点)"
            else:
                r["final_status_label"] = r["final_decision"]
            dropped_ids.append(r["idea_id"])

    shortlisted_rows.sort(
        key=lambda r: (
            r["proposal_code"],
            0 if str(r["final_decision"]).upper().startswith("YES") else 1,
            -r["weighted_score"],
            r["idea_id"],
        )
    )

    # Link FMEA rows for each shortlisted proposal and merge evidence/yellow signs
    linked_fmeas_all: List[Dict[str, Any]] = []
    seen_fmea_ids: Set[str] = set()
    for row in shortlisted_rows:
        linked = link_fmeas_for_idea(row, fmea_rows)
        row["linked_fmea_ids"] = [fm["fmea_id"] for fm in linked]
        row["linked_fmeas"] = linked
        for fm in linked:
            if fm["fmea_id"] not in seen_fmea_ids:
                seen_fmea_ids.add(fm["fmea_id"])
                linked_fmeas_all.append(fm)

        if len(linked) == 1:
            fm = linked[0]
            row["fmea_id_text"] = fm["fmea_id"]
            row["failure_mode_text"] = fm["failure_mode"]
            row["why_chain_text"] = fm["why_chain"]
            row["sod_text"] = f"{fm['S']}/{fm['O']}/{fm['D']}"
            row["rpn_value"] = fm["rpn"]
            row["gate_text"] = fm["gate"]
            row["risk_req_text"] = fm["vave_risk_req"]
        else:
            row["fmea_id_text"] = "\n".join(fm["fmea_id"] for fm in linked)
            row["failure_mode_text"] = "\n".join(f"[{fm['fmea_id']}] {fm['failure_mode']}" for fm in linked)
            row["why_chain_text"] = "\n".join(f"[{fm['fmea_id']}] {fm['why_chain']}" for fm in linked)
            row["sod_text"] = "\n".join(f"[{fm['fmea_id']}] {fm['S']}/{fm['O']}/{fm['D']}" for fm in linked)
            row["rpn_value"] = "\n".join(f"[{fm['fmea_id']}] {fm['rpn']}" for fm in linked)
            if any(fm["ap_level"] == "H" for fm in linked):
                hdr_gate = "官方AP-H(高风险重点控)"
            elif any(fm["effective_gate_level"] == "H" for fm in linked):
                hdr_gate = "企标强控-H(S≥9&O≥2)"
            elif any(fm["effective_gate_level"] == "M" for fm in linked):
                hdr_gate = "官方AP-M(中风险可控)"
            else:
                hdr_gate = "官方AP-L(低风险常规控)"
            row["gate_text"] = hdr_gate + "\n" + "\n".join(f"[{fm['fmea_id']}] {fm['gate']}" for fm in linked)
            row["risk_req_text"] = "\n".join(f"[{fm['fmea_id']}] {fm['vave_risk_req']}" for fm in linked)

        row["max_rpn"] = max(fm["rpn"] for fm in linked)
        row["max_ap"] = "H" if any(fm["ap_level"] == "H" for fm in linked) else ("M" if any(fm["ap_level"] == "M" for fm in linked) else "L")
        row["max_effective_gate"] = (
            "H"
            if any(fm["effective_gate_level"] == "H" for fm in linked)
            else ("M" if any(fm["effective_gate_level"] == "M" for fm in linked) else "L")
        )
        fmea_evs = [fm["evidence_source"] for fm in linked if fm.get("evidence_source")]
        row["merged_evidence_source"] = "; ".join(dict.fromkeys([row["evidence_source"], *fmea_evs]))
        fmea_ys = [ys for fm in linked for ys in str(fm.get("yellow_sign", "")).split(",") if ys]
        row["merged_yellow_signs"] = sorted(set(row["yellow_signs"]) | set(fmea_ys))

    # R2-04: Cleanup singleton MUTEX groups left after <3.50 auto-drop & block dangling references to dropped/rejected PROP-xx
    p4_warnings: List[str] = []
    surviving_codes = {r["proposal_code"] for r in shortlisted_rows}
    dropped_or_rejected_codes = {
        r["proposal_code"]
        for r in eval_rows
        if r["idea_id"] in set(rejected_ids) | set(dropped_ids)
        and r["proposal_code"] not in ("", "PROP-UNASSIGNED")
        and r["proposal_code"] not in surviving_codes
    }
    mg_to_props: Dict[str, Set[str]] = {}
    for row in shortlisted_rows:
        mg = str(row.get("mutex_group", "") or "").strip()
        if mg and mg not in ("-", "—"):
            mg_to_props.setdefault(mg, set()).add(row["proposal_code"])
    singleton_mgs = {mg for mg, pcodes in mg_to_props.items() if len(pcodes) <= 1}
    if singleton_mgs:
        for row in shortlisted_rows:
            mg = str(row.get("mutex_group", "") or "").strip()
            if mg in singleton_mgs:
                row["mutex_group"] = ""
                p4_warnings.append(
                    f"SINGLETON_MUTEX_CLEARED: {row['proposal_code']} 所属互斥组 {mg} 因同组对标案淘汰仅剩 1 项，已自动转为独立主推"
                )

    for row in shortlisted_rows:
        for fld_lbl, fld_txt in (
            ("vave_risk_req", row.get("risk_req_text", "")),
            ("offsetting_cost_risk", row.get("offsetting_cost_risk", "")),
        ):
            refs = set(PROP_CODE_TOKEN_RE.findall(str(fld_txt or "")))
            bad_refs = sorted(refs & dropped_or_rejected_codes)
            if bad_refs:
                raise ValueError(
                    f"DANGLING_DROPPED_PROP_REF: 入围行 {row['idea_id']} ({row['proposal_code']}) 的 {fld_lbl} "
                    f"引用了已被淘汰/否决的提案编号 {bad_refs}，请清理交叉文本后重试！"
                )

    dual_track_summary, prop_status_by_code = _build_p4_dual_track_preview(
        p0=p0,
        p1=p1,
        snapshot=snapshot,
        shortlisted_rows=shortlisted_rows,
        ideas_by_id=ideas_by_id,
        fx_usd_cny=fx_usd_cny,
        p5_roi_path=p5_roi_path,
        run_dir=run_dir,
    )
    for row in shortlisted_rows:
        row["mutex_status"] = prop_status_by_code.get(row["proposal_code"], "独立(主推)")

    prop_pkg_overrides = inp.get("proposal_packages", {}) if isinstance(inp.get("proposal_packages"), dict) else {}
    _enrich_proposals_for_human_view(
        proposals=dual_track_summary.get("proposals", []),
        shortlisted_rows=shortlisted_rows,
        snapshot=snapshot,
        p1=p1,
        cost_mode=cost_mode,
        prop_pkg_overrides=prop_pkg_overrides,
        fx_usd_cny=fx_usd_cny,
    )

    full_eval = {
        "generated_at": _now_iso(),
        "assembly_part_no": p1["assembly_part_no"],
        "component_name": component_name,
        "fx_usd_cny": fx_usd_cny,
        "weights": weights,
        "baseline": baseline_row,
        "evaluations": eval_rows,
        "warnings": list(dict.fromkeys(p4_warnings)),
        "reject_count": len(rejected_ids),
        "drop_count": len(dropped_ids),
        "shortlisted_count": len(shortlisted_rows),
    }
    full_fmea = {
        "generated_at": _now_iso(),
        "assembly_part_no": p1["assembly_part_no"],
        "fmea_rows": fmea_rows,
    }
    merged_shortlist = {
        "generated_at": _now_iso(),
        "assembly_part_no": p1["assembly_part_no"],
        "component_name": component_name,
        "fx_usd_cny": fx_usd_cny,
        "weights": weights,
        "baseline": baseline_row,
        "shortlisted": shortlisted_rows,
        "proposal_summary": dual_track_summary.get("proposals", []),
        "mutex_resolutions": dual_track_summary.get("mutex_resolutions", {}),
        "portfolio_net_saving_pct": dual_track_summary.get("portfolio_metrics", {}).get("portfolio_net_saving_pct", 0.0),
        "excluded_reject_ids": rejected_ids,
        "excluded_drop_ids": dropped_ids,
    }

    p4_dir = os.path.join(run_dir, "P4")
    os.makedirs(p4_dir, exist_ok=True)
    with open(os.path.join(p4_dir, "p4_full_evaluation_incl_reject.json"), "w", encoding="utf-8") as fp:
        json.dump(full_eval, fp, ensure_ascii=False, indent=2)
    with open(os.path.join(p4_dir, "p4_fmea_baseline.json"), "w", encoding="utf-8") as fp:
        json.dump(full_fmea, fp, ensure_ascii=False, indent=2)
    with open(os.path.join(p4_dir, "p4_merged_shortlist.json"), "w", encoding="utf-8") as fp:
        json.dump(merged_shortlist, fp, ensure_ascii=False, indent=2)

    os.makedirs(final_dir, exist_ok=True)
    stem, version, safe_name = resolve_versioned_stem(
        final_dir=final_dir,
        component_name=component_name,
        assembly_part_no=p1["assembly_part_no"],
        date_str=date_str,
    )
    xlsx_path = os.path.join(final_dir, f"{stem}.xlsx")
    md_path = os.path.join(final_dir, f"{stem}.md")
    manifest_path = os.path.join(p4_dir, "final_manifest.json")

    export_final_xlsx(
        xlsx_path=xlsx_path,
        assy_no=p1["assembly_part_no"],
        component_name=component_name,
        version=version,
        cost_mode=p1["cost_mode"],
        weights=weights,
        baseline_row=baseline_row,
        shortlisted_rows=shortlisted_rows,
        linked_fmeas=linked_fmeas_all,
        rejected_ids=rejected_ids,
        dropped_ids=dropped_ids,
        run_dir=run_dir,
        dual_track_summary=dual_track_summary,
    )
    export_final_md(
        md_path=md_path,
        assy_no=p1["assembly_part_no"],
        component_name=component_name,
        version=version,
        cost_mode=p1["cost_mode"],
        weights=weights,
        baseline_row=baseline_row,
        shortlisted_rows=shortlisted_rows,
        rejected_ids=rejected_ids,
        dropped_ids=dropped_ids,
        run_dir=run_dir,
        dual_track_summary=dual_track_summary,
    )

    all_ys = sorted(
        set(baseline_row["yellow_signs"])
        | {ys for r in shortlisted_rows for ys in r["merged_yellow_signs"]}
    )
    manifest = {
        "generated_at": _now_iso(),
        "run_id": os.path.basename(os.path.normpath(run_dir)),
        "assembly_part_no": p1["assembly_part_no"],
        "component_name": component_name,
        "safe_component_name": safe_name,
        "version": version,
        "cost_mode": p1["cost_mode"],
        "fx_usd_cny": fx_usd_cny,
        "sheet_names": [SUMMARY_SHEET_NAME, TRACE_SHEET_NAME],
        "summary_sheet_columns": len(SUMMARY_HEADERS),
        "final_sheet_columns": 29,
        "portfolio_net_saving_pct": dual_track_summary.get("portfolio_metrics", {}).get("portfolio_net_saving_pct", 0.0),
        "final_shortlisted_count": len(shortlisted_rows),
        "final_idea_count": len(shortlisted_rows),
        "final_reject_count": 0,
        "final_drop_count": 0,
        "excluded_reject_count": len(rejected_ids),
        "excluded_reject_ids": rejected_ids,
        "excluded_drop_count": len(dropped_ids),
        "excluded_drop_ids": dropped_ids,
        "fmea_count": len(linked_fmeas_all),
        "yellow_signs_active": all_ys,
        "audit_trail_path": os.path.abspath(run_dir),
        "deliverables": {
            "xlsx": os.path.abspath(xlsx_path),
            "md": os.path.abspath(md_path),
        },
    }
    with open(manifest_path, "w", encoding="utf-8") as fp:
        json.dump(manifest, fp, ensure_ascii=False, indent=2)

    return manifest


def _clean_human_risk_text(raw_text: str) -> str:
    """去除 FMEA 内部标签前缀 [FM-xx] 及冗余编号，保留面向人审的工程风险与落地必做验证要求。"""
    cleaned_lines: List[str] = []
    for ln in str(raw_text or "").splitlines():
        s = re.sub(r"^\[FM-[A-Za-z0-9\-]+\]\s*", "", ln.strip())
        if s and s not in cleaned_lines:
            cleaned_lines.append(s)
    return "；".join(cleaned_lines) or "须完成量产前常规 DV/PV 台架验证"


def _enrich_proposals_for_human_view(
    proposals: List[Dict[str, Any]],
    shortlisted_rows: List[Dict[str, Any]],
    snapshot: Dict[str, Any],
    p1: Dict[str, Any],
    cost_mode: str,
    prop_pkg_overrides: Optional[Dict[str, Any]] = None,
    fx_usd_cny: float = DEFAULT_FX_USD_CNY,
) -> None:
    """为每个提案包装配人审页所需的中文组件/零部件名称、核心方案摘要、去重风险说明及 B+C/单车降本溯源备注。"""
    pkg_ov = prop_pkg_overrides or {}
    rows_by_prop: Dict[str, List[Dict[str, Any]]] = {}
    for r in shortlisted_rows:
        rows_by_prop.setdefault(r["proposal_code"], []).append(r)

    p1_by_no = {str(x.get("part_no", "")).strip(): x for x in p1.get("lines", [])}
    bom_by_no = {str(x.get("part_no", "")).strip(): x for x in snapshot.get("bom_rows", [])}

    for pr in proposals:
        pcode = pr["proposal_code"]
        prows = rows_by_prop.get(pcode, [])
        ov = pkg_ov.get(pcode, {}) if isinstance(pkg_ov.get(pcode), dict) else {}

        tparts: List[str] = []
        for r in prows:
            for tp in r.get("target_part_nos", []):
                if tp not in tparts:
                    tparts.append(tp)
        comp_cn, part_cn = resolve_proposal_component_and_part_names(tparts, snapshot, p1)
        pr["component_names"] = ov.get("component_names") or comp_cn
        pr["part_names"] = ov.get("part_names") or part_cn

        yes_summaries = [
            str(r.get("summary", "")).strip()
            for r in prows
            if str(r.get("final_decision", "")).upper().startswith("YES") and str(r.get("summary", "")).strip()
        ]
        all_summaries = [str(r.get("summary", "")).strip() for r in prows if str(r.get("summary", "")).strip()]
        core_sum = ov.get("summary") or ov.get("core_content") or ("；".join(dict.fromkeys(yes_summaries)) if yes_summaries else "；".join(dict.fromkeys(all_summaries)))
        pr["core_content"] = normalize_currency_to_cny(core_sum or "详见附页工程方案明细", fx_usd_cny)

        f_modes: List[str] = []
        risk_reqs: List[str] = []
        for r in prows:
            fm_txt = _clean_human_risk_text(r.get("failure_mode_text", ""))
            req_txt = _clean_human_risk_text(r.get("risk_req_text", ""))
            if fm_txt and fm_txt not in f_modes:
                f_modes.append(fm_txt)
            if req_txt and req_txt not in risk_reqs:
                risk_reqs.append(req_txt)
        default_risk_val = f"风险：{'；'.join(f_modes)}｜必做验证：{'；'.join(risk_reqs)}" if f_modes else "；".join(risk_reqs)
        pr["risk_and_validation"] = normalize_currency_to_cny(
            ov.get("risk_summary") or ov.get("risk_and_validation") or default_risk_val, fx_usd_cny
        )

        off_list = [x.strip() for x in pr.get("offsetting_cost_risks", []) if str(x).strip()]
        if ov.get("offsetting_risk_summary") or ov.get("offsetting_summary"):
            off_raw = str(ov.get("offsetting_risk_summary") or ov.get("offsetting_summary")).strip()
        elif len(off_list) <= 1:
            off_raw = off_list[0] if off_list else "无显式伴随增本风险（量产前按变更管理流程复核）"
        else:
            off_raw = off_list[0] + f"（另含 {len(off_list) - 1} 项协同工装/验证微调，详见溯源页）"
        pr["offsetting_summary"] = normalize_currency_to_cny(off_raw, fx_usd_cny)

        if cost_mode in TRACK_A_MODES:
            src_hints: List[str] = []
            for tp in tparts:
                cs = str(bom_by_no.get(tp, {}).get("cost_source") or p1_by_no.get(tp, {}).get("evidence_source") or "").strip()
                if cs and cs not in src_hints:
                    src_hints.append(cs)
            unit_note = f"单车降本：基于实价/锚点基线推算（来源：{'; '.join(src_hints[:2]) or cost_mode}）"
        else:
            unit_note = "单车降本：当前无合同/目标基准单价，仅做四段式成本占比测算（待采购核实单价后核算CNY）"
        unit_note = normalize_currency_to_cny(unit_note, fx_usd_cny)

        bc_prov = str(pr.get("bc_provenance_label") or "").strip()
        if not bc_prov:
            if float(pr.get("total_bc_cny") or 0.0) <= 0.0:
                bc_prov = "【零新增投入】无新增模具或试验投资"
            else:
                bc_prov = "【预估数据-待核价】工程类比预估（尚未取得供应商/试验室正式报价，立项前须正式核价）"
        bc_prov = normalize_currency_to_cny(bc_prov, fx_usd_cny)
        bc_prov = re.sub(r"（尚未取得[^）]+）\s*（尚未取得[^）]+）", lambda m: m.group(0).split("）")[0] + "）", bc_prov)
        pr["unit_provenance_note"] = unit_note
        pr["bc_provenance_label"] = bc_prov
        pr["remark_text"] = f"{unit_note}\nB+C投入：{bc_prov}"


def export_final_xlsx(
    xlsx_path: str,
    assy_no: str,
    component_name: str,
    version: str,
    cost_mode: str,
    weights: List[float],
    baseline_row: Dict[str, Any],
    shortlisted_rows: List[Dict[str, Any]],
    linked_fmeas: List[Dict[str, Any]],
    rejected_ids: List[str],
    dropped_ids: List[str],
    run_dir: str,
    dual_track_summary: Optional[Dict[str, Any]] = None,
) -> None:
    wb = openpyxl.Workbook()
    hdr_fill = PatternFill("solid", fgColor="1F4E78")
    sub_fill = PatternFill("solid", fgColor="D9E1F2")
    base_fill = PatternFill("solid", fgColor="FFF2CC")
    yes_fill = PatternFill("solid", fgColor="E2EFDA")
    merge_fill = PatternFill("solid", fgColor="F2F7FF")
    hold_fill = PatternFill("solid", fgColor="EDEDED")
    warn_fill = PatternFill("solid", fgColor="FCE4D6")
    review_fill = PatternFill("solid", fgColor="FFFDF2")
    hdr_font = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF")
    bold_font = Font(name="Microsoft YaHei", size=10, bold=True)
    reg_font = Font(name="Microsoft YaHei", size=9.5)

    dts = dual_track_summary or {}
    pm = dts.get("portfolio_metrics", {})
    aa = dts.get("account_a", {})
    bc = dts.get("account_bc", {})
    pb = dts.get("payback_months", {})
    ctx_p = dts.get("context_params", {})
    g3 = dts.get("gate_03", {})
    proposals = dts.get("proposals", [])
    primary_proposals = [pr for pr in proposals if pr.get("included_in_portfolio", True)]
    all_ys = sorted(
        set(baseline_row["yellow_signs"])
        | {ys for r in shortlisted_rows for ys in r["merged_yellow_signs"]}
        | set(dts.get("yellow_signs_active", []))
    )

    # =========================================================================
    # Sheet 1: 降本提案汇总（人审页） — Pure 12-Col Human Review View (A..L)
    # =========================================================================
    ws1 = wb.active
    ws1.title = SUMMARY_SHEET_NAME

    ws1["A1"] = f"VAVE 降本提案汇总（人审页）：{component_name}（{version}）"
    ws1["A1"].font = Font(name="Microsoft YaHei", size=12, bold=True, color="1F4E78")
    ws1.merge_cells("A1:L1")
    ws1.row_dimensions[1].height = 28

    q_val = ctx_p.get("annual_volume_q")
    l_val = ctx_p.get("remaining_life_l")
    t_rate = ctx_p.get("target_saving_rate")
    max_pb = ctx_p.get("max_payback_months")
    net_sav = float(pm.get("portfolio_net_saving_pct", 0.0) or 0.0)
    target_met_str = "已达成目标" if (t_rate and net_sav + 1e-9 >= float(t_rate)) else "未达目标(见缺口说明)"

    ws1["A2"] = "商业边界与目标"
    ws1["A2"].font = bold_font
    ws1["B2"] = (
        f"年产量 Q={int(q_val):,} 套/年｜剩余生命周期 {l_val} 年｜"
        f"目标降本率 {float(t_rate or 0.0)*100:.2f}%｜允许最长回收期 {max_pb} 月"
        if q_val is not None
        else f"成本口径：{cost_mode}"
    )
    ws1.merge_cells("B2:G2")
    ws1["H2"] = "拟主推提案数"
    ws1["H2"].font = bold_font
    ws1["I2"] = f"{len(primary_proposals)} 项"
    ws1["J2"] = "组合去重净降幅"
    ws1["J2"].font = bold_font
    ws1["K2"] = net_sav
    ws1["K2"].number_format = "0.00%"
    ws1["K2"].font = bold_font
    ws1["L2"] = f"{target_met_str}"
    ws1.row_dimensions[2].height = 24

    bc_grade_sum = str(bc.get("bc_cost_grade_summary", "ESTIMATED_ENGINEERING"))
    bc_note_short = (
        "含工程预估数据，立项前须由供应商与试验室正式报价核实"
        if bc_grade_sum in ("ESTIMATED_ENGINEERING", "MIXED_QUOTED_ESTIMATED")
        else ("已附正式报价来源" if bc_grade_sum == "QUOTED_VENDOR" else "零新增模具及台架投资")
    )
    ws1["A3"] = "B+C总投(CNY)"
    ws1["A3"].font = bold_font
    ws1["B3"] = float(bc.get("total_investment_bc_cny", 0.0) or 0.0)
    ws1["B3"].number_format = "#,##0.00"
    ws1["B3"].font = bold_font
    ws1["C3"] = bc_note_short
    ws1["C3"].font = bold_font if "预估" in bc_note_short else reg_font
    ws1.merge_cells("C3:E3")
    ws1["F3"] = "财务与收益评估结论"
    ws1["F3"].font = bold_font
    if cost_mode in TRACK_A_MODES and aa.get("baseline_unit_cost_cny") is not None:
        ws1["G3"] = (
            f"总成实价基准 {aa.get('baseline_unit_cost_cny'):,.2f} CNY｜"
            f"单车净降本 {aa.get('unit_saving_cny'):,.2f} CNY｜"
            f"年化降本 {aa.get('annual_saving_a_cny'):,.2f} CNY｜"
            f"静态回收期（基准/保守/悲观）{pb.get('base_100pct')}/{pb.get('conservative_85pct')}/{pb.get('pessimistic_70pct')} 月"
        )
    else:
        ws1["G3"] = (
            f"当前无采购基准单价，严禁推算人民币回收期；"
            f"当总成采购实价 ≥ {dts.get('breakeven_baseline_price_cny')} CNY 时可在 {max_pb} 个月内收回 B+C 投入"
        )
    ws1.merge_cells("G3:L3")
    ws1.row_dimensions[3].height = 28

    dec_cn_map = {
        "GO": "建议通过并立项实施 (GO)",
        "CONDITIONAL_GO": "有条件通过：须完成必做验证与正式核价后切换",
        "HOLD_GATE_03": "挂起待核：需补充非研发独立复核人签字",
        "TARGET_GAP_REPORT": "未达降本目标：需管理层确认目标缺口或放宽工程边界",
        "LOOP-03_TRIGGERED": "回收期超限：需重新优化方案投资或周期",
        "PENDING_P5": "待完成终版决策同步",
    }
    raw_dec = str(dts.get("decision", "PENDING_P5"))
    rev_txt = f"｜独立复核：{g3.get('independent_reviewer')}（{g3.get('independent_reviewer_dept')}）" if g3.get("independent_reviewer") else ""
    ws1["A4"] = "评审结论"
    ws1["A4"].font = bold_font
    ws1["B4"] = dec_cn_map.get(raw_dec, raw_dec) + rev_txt
    ws1["B4"].font = bold_font
    ws1.merge_cells("B4:L4")
    ws1.row_dimensions[4].height = 24

    for rr in (2, 3, 4):
        for cc in range(1, 13):
            c = ws1.cell(rr, cc)
            c.border = THIN_BORDER
            if not c.fill or c.fill.fill_type is None:
                c.fill = sub_fill if cc in (1, 6, 8, 10) else PatternFill("solid", fgColor="F9FAFC")
            c.alignment = Alignment(vertical="center", wrap_text=True, horizontal="center" if cc in (9, 11, 12) and rr == 2 else "left")

    ws1["A5"] = "以下仅列示拟主推实施的降本提案包（按“提案包编号”关联《全量过程与证据溯源页》；组合净降幅按同零件乘法衰减去重；含AI初评YS_AI_PRELIMINARY_SCORE；“专家评审意见”列供评审专家填写）"
    ws1["A5"].font = bold_font
    ws1.merge_cells("A5:L5")
    ws1.row_dimensions[5].height = 22

    for c_idx, h in enumerate(SUMMARY_HEADERS, start=1):
        cell = ws1.cell(6, c_idx, h)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER
    ws1.row_dimensions[6].height = 34

    s1_widths = [13, 22, 28, 38, 13, 18, 16, 13, 38, 32, 24, 42]
    s1_r = 7
    base_cost_a = aa.get("baseline_unit_cost_cny")
    for pr in primary_proposals:
        if cost_mode in TRACK_A_MODES and base_cost_a is not None:
            unit_cell_val: Any = round(float(base_cost_a) * float(pr.get("proposal_net_saving_pct", 0.0)), 2)
        else:
            unit_cell_val = "待采购提供基准单价后核算"
        lt_val = pr.get("lead_time_months")
        row_vals = [
            pr["proposal_code"],
            pr.get("component_names") or component_name,
            pr.get("part_names") or component_name,
            pr.get("core_content") or "",
            float(pr.get("proposal_net_saving_pct", 0.0) or 0.0),
            unit_cell_val,
            float(pr.get("total_bc_cny", 0.0) or 0.0),
            float(lt_val) if lt_val is not None else "待核定",
            pr.get("risk_and_validation") or "须完成量产前常规 DV/PV 台架验证",
            pr.get("offsetting_summary") or "无显式伴随增本风险",
            "",
            pr.get("remark_text") or "",
        ]
        for c_idx, val in enumerate(row_vals, start=1):
            c = ws1.cell(s1_r, c_idx, val)
            c.font = bold_font if c_idx == 1 else reg_font
            c.border = THIN_BORDER
            c.fill = review_fill if c_idx == 11 else yes_fill
            c.alignment = Alignment(
                vertical="center",
                wrap_text=True,
                horizontal="center" if c_idx in (1, 5, 6, 7, 8) else "left",
            )
            if c_idx == 5:
                c.number_format = "0.00%"
            elif c_idx == 6 and isinstance(val, (int, float)):
                c.number_format = "#,##0.00"
            elif c_idx == 7:
                c.number_format = "#,##0.00"
            elif c_idx == 8 and isinstance(val, (int, float)):
                c.number_format = "0.0"
        ws1.row_dimensions[s1_r].height = _calc_row_height(row_vals, s1_widths, min_h=30.0)
        s1_r += 1

    for idx, w in enumerate(s1_widths, start=1):
        ws1.column_dimensions[get_column_letter(idx)].width = w
    ws1.freeze_panes = "A7"

    # =========================================================================
    # Sheet 2: 全量过程与证据溯源页 — Full 29-Col Audit + Ledger (A..AC)
    # =========================================================================
    ws = wb.create_sheet(TRACE_SHEET_NAME)

    ws["A1"] = f"全量过程与证据溯源页（Sheet 2 · 唯一关联键：提案包编号）：{component_name} ({assy_no}) {version}"
    ws["A1"].font = Font(name="Microsoft YaHei", size=12, bold=True, color="1F4E78")
    ws.merge_cells("A1:AC1")
    ws.row_dimensions[1].height = 28

    ws["A2"] = "交付版本"
    ws["B2"] = f"{version} ({cost_mode})"
    ws["C2"] = "入围提案明细"
    ws["D2"] = f"全量建议入围/协同方案共 {len(shortlisted_rows)} 条（已排除 {len(rejected_ids)} 条 REJECT 与 {len(dropped_ids)} 条 DROP）"
    ws["L2"] = "过程隔离索引"
    ws["M2"] = f"REJECT={rejected_ids or '无'}; DROP={dropped_ids or '无'} -> 详见 {os.path.abspath(run_dir)}\\P4"
    ws.merge_cells("D2:K2")
    ws.merge_cells("M2:AC2")
    ws.row_dimensions[2].height = 24

    ws["A3"] = "冻结权重→"
    ws["A3"].font = bold_font
    ws["B3"] = "五维量化评价锚点见 SOP-E3"
    ws["D3"] = "降本30% / 风控25% / 投资20% / 周期15% / DFMA10%"
    for idx, w in enumerate(weights):
        c_idx = 5 + idx
        ws.cell(3, c_idx, w).number_format = "0%"
        ws.cell(3, c_idx).fill = sub_fill
        ws.cell(3, c_idx).font = bold_font
    ws["J3"] = "=SUM(E3:I3)"
    ws["J3"].number_format = "0%"
    ws["J3"].font = bold_font
    ws["K3"] = '=IF(ABS(J3-1)<0.0001,"PASS(权重=100%)","FAIL")'
    ws["K3"].font = bold_font
    ws.row_dimensions[3].height = 24

    ws["A4"] = baseline_row["proposal_code"]
    ws["B4"] = baseline_row["idea_id"]
    ws["C4"] = baseline_row["source_method"]
    ws["D4"] = baseline_row["summary"]
    for s_i, sv in enumerate(baseline_row["scores"]):
        ws.cell(4, 5 + s_i, sv)
    ws["J4"] = "=SUMPRODUCT(E4:I4,$E$3:$I$3)"
    ws["J4"].number_format = "0.00"
    ws["K4"] = "=0"
    ws["K4"].number_format = "+0.00;-0.00;0.00"
    ws["L4"] = baseline_row["final_decision"]
    ws["M4"] = baseline_row["component_hierarchy_text"]
    ws["N4"] = "—"
    ws["O4"] = "现状基线基准线 (BASELINE=3.00)"
    ws["P4"] = baseline_row["proposal_group"]
    ws["Q4"] = "—"
    ws["R4"] = "—"
    ws["S4"] = "基准参照"
    ws["T4"] = "新方案须通过Stage1安全硬门禁并绑定真实FMEA风控措施"
    ws["U4"] = baseline_row["evidence_source"]
    ws["V4"] = ", ".join(baseline_row["yellow_signs"]) or "无"
    ws["W4"] = baseline_row["optimization_level"]
    ws["X4"] = 0.0
    ws["X4"].number_format = "0.00%"
    ws["Y4"] = baseline_row["unit_saving_display"]
    ws["Z4"] = baseline_row["mutex_status"]
    ws["AA4"] = baseline_row["offsetting_cost_risk"]
    ws["AB4"] = "BASELINE=100%"
    ws["AC4"] = "现状基线无新增 B+C 投入"
    for c_idx in range(1, 30):
        cell = ws.cell(4, c_idx)
        cell.font = bold_font
        cell.fill = base_fill
        cell.border = THIN_BORDER
        cell.alignment = Alignment(
            vertical="center",
            wrap_text=True,
            horizontal="center" if c_idx in (1, 2, 5, 6, 7, 8, 9, 10, 11, 14, 17, 18, 19, 23, 24, 25, 26) else "left",
        )
    ws.row_dimensions[4].height = 30

    ws["A5"] = "§A+§B 全量入围方案、BOM组件层级路径、FAST-FMEA 风险、CALC推导算式与 B+C 数据属性溯源表（29列 · 按提案包编号关联人审页）"
    ws["A5"].font = bold_font
    ws.merge_cells("A5:AC5")
    ws.row_dimensions[5].height = 24

    headers = [
        "提案包编号",
        "创意编号 (idea_id)",
        "来源方法论",
        "降本方案摘要",
        "降本(30%)",
        "风控(25%)",
        "投资(20%)",
        "周期(15%)",
        "DFMA(10%)",
        "加权总分",
        "相对基准Δ",
        "入围状态",
        "组件层级路径 (L1→L2→L3→...)",
        "关联fmea_id",
        "潜在失效模式",
        "失效后果链(FAST Why)",
        "S/O/D",
        "基线RPN",
        "门禁等级",
        "VAVE变更强制风控要求",
        "证据来源 (evidence_source)",
        "激活诚实黄签 (yellow_signs)",
        "优化层级",
        "预估降幅%",
        "单车降本(CNY)",
        "互斥组/组合选择状态",
        "伴随增本对冲风险",
        "降幅推导算式 (CALC)",
        "B+C分项投入与数据来源核实",
    ]
    for c_idx, h in enumerate(headers, start=1):
        cell = ws.cell(6, c_idx, h)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER
    ws.row_dimensions[6].height = 36

    col_widths = [14, 18, 18, 36, 11, 11, 11, 11, 13, 11, 11, 24, 46, 14, 28, 34, 14, 12, 18, 36, 38, 38, 18, 13, 22, 24, 34, 34, 42]
    cur_r = 7
    for row in shortlisted_rows:
        b_v = float(row.get("tooling_b_cny") or 0.0)
        c_v = float(row.get("validation_c_cny") or 0.0)
        bc_g = str(row.get("bc_cost_grade") or "ESTIMATED_ENGINEERING")
        bc_s = str(row.get("bc_cost_source") or "工程类比预估")
        bc_cell_txt = f"B={b_v:,.2f} / C={c_v:,.2f} CNY｜[{bc_g}] {bc_s}"

        ws.cell(cur_r, 1, row["proposal_code"])
        ws.cell(cur_r, 2, row["idea_id"])
        ws.cell(cur_r, 3, row["source_method"])
        ws.cell(cur_r, 4, row["summary"])
        for s_i, sv in enumerate(row["scores"]):
            ws.cell(cur_r, 5 + s_i, sv)
        ws.cell(cur_r, 10, f"=SUMPRODUCT(E{cur_r}:I{cur_r},$E$3:$I$3)").number_format = "0.00"
        ws.cell(cur_r, 11, f"=J{cur_r}-$J$4").number_format = "+0.00;-0.00;0.00"
        ws.cell(cur_r, 12, row.get("final_status_label") or row["final_decision"])
        ws.cell(cur_r, 13, row["component_hierarchy_text"])
        ws.cell(cur_r, 14, row["fmea_id_text"])
        ws.cell(cur_r, 15, row["failure_mode_text"])
        ws.cell(cur_r, 16, row["why_chain_text"])
        ws.cell(cur_r, 17, row["sod_text"])
        ws.cell(cur_r, 18, row["rpn_value"])
        ws.cell(cur_r, 19, row["gate_text"])
        ws.cell(cur_r, 20, row["risk_req_text"])
        ws.cell(cur_r, 21, row["merged_evidence_source"])
        ws.cell(cur_r, 22, ", ".join(row["merged_yellow_signs"]) or "无")
        ws.cell(cur_r, 23, row["optimization_level"])
        c_sav = ws.cell(cur_r, 24, float(row.get("estimated_saving_pct", 0.0) or 0.0))
        c_sav.number_format = "0.00%"
        u_disp = row.get("unit_saving_display")
        c_unit = ws.cell(cur_r, 25, u_disp)
        if isinstance(u_disp, (int, float)):
            c_unit.number_format = "#,##0.00"
        ws.cell(cur_r, 26, row.get("mutex_status", "独立(主推)"))
        ws.cell(cur_r, 27, row.get("offsetting_cost_risk", "无显式增本风险(待量产复核)"))
        ws.cell(cur_r, 28, row.get("saving_derivation") or "—")
        ws.cell(cur_r, 29, bc_cell_txt)

        is_yes = str(row["final_decision"]).upper().startswith("YES")
        is_hold = "HOLD" in str(row.get("mutex_status", "")).upper()
        row_fill = hold_fill if is_hold else (yes_fill if is_yes else merge_fill)
        row_texts = [ws.cell(cur_r, c_i).value for c_i in range(1, 30)]
        for c_idx in range(1, 30):
            cell = ws.cell(cur_r, c_idx)
            cell.font = reg_font
            cell.border = THIN_BORDER
            cell.alignment = Alignment(
                vertical="center",
                wrap_text=True,
                horizontal="center" if c_idx in (1, 2, 5, 6, 7, 8, 9, 10, 11, 14, 17, 18, 19, 23, 24, 25, 26) else "left",
            )
            if (row.get("max_rpn", 0) >= 70 or row.get("max_effective_gate") == "H" or row.get("max_ap") == "H") and c_idx in (18, 19):
                cell.fill = warn_fill
            else:
                cell.fill = row_fill
        ws.row_dimensions[cur_r].height = _calc_row_height(row_texts, col_widths, min_h=28.0)
        cur_r += 1

    # §C Embedded Provenance & Yellow-Sign Audit Ledger inside Sheet 2
    cur_r += 1
    ws.cell(cur_r, 1, "§C 终版数据溯源与诚实黄签台账（仅含入围方案与关联FMEA，不含 REJECT/DROP）").font = bold_font
    ws.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=6)
    cur_r += 1
    s3_hdrs = ["记录类型", "提案包编号", "对象/创意ID", "状态归属", "来源溯源 (evidence_source)", "激活诚实黄签 (yellow_signs)"]
    for c_idx, h in enumerate(s3_hdrs, start=1):
        c = ws.cell(cur_r, c_idx, h)
        c.fill = hdr_fill
        c.font = hdr_font
        c.border = THIN_BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[cur_r].height = 28
    cur_r += 1

    ledger_entries = [
        ("现状基准", "BASELINE", baseline_row["idea_id"], baseline_row["final_decision"], baseline_row["evidence_source"], ", ".join(baseline_row["yellow_signs"]) or "无"),
    ]
    for r in shortlisted_rows:
        ledger_entries.append(("入围方案", r["proposal_code"], r["idea_id"], r["final_decision"], r["merged_evidence_source"], ", ".join(r["merged_yellow_signs"]) or "无"))
    for fm in linked_fmeas:
        ledger_entries.append(("关联FMEA", fm["related_proposal"], fm["fmea_id"], f"RPN={fm['rpn']} | {fm['gate']}", fm["evidence_source"], fm["yellow_sign"]))
    ledger_entries.append(("全局激活黄签", "PORTFOLIO", dts.get("decision", "PENDING_P5"), f"B+C等级={bc_grade_sum}", f"审计轨迹={os.path.abspath(run_dir)}", ", ".join(all_ys) or "无"))

    for tup in ledger_entries:
        for c_idx, val in enumerate(tup, start=1):
            c = ws.cell(cur_r, c_idx, val)
            c.font = reg_font
            c.border = THIN_BORDER
            c.alignment = Alignment(vertical="center", wrap_text=True)
        ws.row_dimensions[cur_r].height = 24
        cur_r += 1

    for i, w in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A7"

    wb.save(xlsx_path)


def _md_cell(val: Any) -> str:
    return str(val).replace("|", "\\|").replace("\n", "<br>")


def export_final_md(
    md_path: str,
    assy_no: str,
    component_name: str,
    version: str,
    cost_mode: str,
    weights: List[float],
    baseline_row: Dict[str, Any],
    shortlisted_rows: List[Dict[str, Any]],
    rejected_ids: List[str],
    dropped_ids: List[str],
    run_dir: str,
    dual_track_summary: Optional[Dict[str, Any]] = None,
) -> None:
    all_ys = sorted(
        set(baseline_row["yellow_signs"])
        | {ys for r in shortlisted_rows for ys in r["merged_yellow_signs"]}
    )
    dts = dual_track_summary or {}
    all_ys = sorted(set(all_ys) | set(dts.get("yellow_signs_active", [])))
    pm = dts.get("portfolio_metrics", {})
    aa = dts.get("account_a", {})
    bc = dts.get("account_bc", {})
    pb = dts.get("payback_months", {})
    ctx_p = dts.get("context_params", {})
    g3 = dts.get("gate_03", {})
    proposals = dts.get("proposals", [])
    primary_proposals = [pr for pr in proposals if pr.get("included_in_portfolio", True)]
    bc_grade_sum = str(bc.get("bc_cost_grade_summary", "ESTIMATED_ENGINEERING"))

    dec_cn_map = {
        "GO": "建议通过并立项实施",
        "CONDITIONAL_GO": "有条件通过（须完成必做试验验证与正式核价后切换）",
        "HOLD_GATE_03": "挂起待核（需补充非研发独立复核人签字）",
        "TARGET_GAP_REPORT": "未达降本目标（见目标缺口报告）",
        "LOOP-03_TRIGGERED": "回收期超限（须优化投资或周期）",
        "PENDING_P5": "待完成终版决策同步",
    }
    raw_dec = str(dts.get("decision", "PENDING_P5"))
    rev_txt = f"（独立复核：{g3.get('independent_reviewer')} / {g3.get('independent_reviewer_dept')}）" if g3.get("independent_reviewer") else ""

    lines = [
        f"# VAVE 降本提案汇总（人审页）：{component_name}（`{version}`）",
        "",
        "## 一、管理层与工程人审汇总报告",
        f"- **最终评审结论**：**{dec_cn_map.get(raw_dec, raw_dec)}**{rev_txt}",
        f"- **商业前提**：年产量 `Q={ctx_p.get('annual_volume_q', 0):,.0f}` 台/年 ｜ 生命周期 `{ctx_p.get('remaining_life_l', 0)} 年` ｜ 目标降本率 `{float(ctx_p.get('target_saving_rate', 0.0))*100:.2f}%` ｜ 允许最长回收期 `{ctx_p.get('max_payback_months', 0)} 月`",
        f"- **主推组合净降幅**：**`{pm.get('portfolio_net_saving_pct', 0.0)*100:.2f}%`**（共拟主推 **`{len(primary_proposals)}`** 个降本提案包；按同零件乘法衰减去重；AI初评见 `YS_AI_PRELIMINARY_SCORE`）",
        f"- **预估 B+C 一次性总投入**：**`{bc.get('total_investment_bc_cny', 0.0):,.2f} CNY`**"
        + ("（**注：含工程预估数据，立项前须完成供应商与试验室正式报价核实**）" if bc_grade_sum in ("ESTIMATED_ENGINEERING", "MIXED_QUOTED_ESTIMATED") else ""),
    ]
    if cost_mode in TRACK_A_MODES and aa.get("baseline_unit_cost_cny") is not None:
        lines.append(
            f"- **财务与回收期测算**：总成实价基准 `{aa.get('baseline_unit_cost_cny'):,.2f} CNY` ｜ 单车净降本 `{aa.get('unit_saving_cny'):,.2f} CNY` ｜ "
            f"年化净省 `{aa.get('annual_saving_a_cny'):,.2f} CNY` ｜ 静态回收期（基准/保守/悲观）= `{pb.get('base_100pct')} / {pb.get('conservative_85pct')} / {pb.get('pessimistic_70pct')}` 月"
        )
    else:
        lines.append(
            f"- **财务评估说明**：当前无采购合同基准单价，不推算人民币降本额与回收期；"
            f"当采购核实总成实际单价 $\\ge$ **`{dts.get('breakeven_baseline_price_cny')} CNY`** 时，可在 `{ctx_p.get('max_payback_months', 0)}` 个月内收回 B+C 投入"
        )

    lines.extend([
        "",
        "| 提案包编号 | 对应组件/子总成名称 | 对应零部件名称 | 降本方案核心内容 | 预估降本幅度(%) | 预计单车降本(CNY) | 预估B+C投入(CNY) | 预计实施周期(月) | 主要工程风险与落地必做验证 | 伴随增本与对冲说明 | 专家评审意见 | 备注 |",
        "|---|---|---|---|---|---|---|---|---|---|---|---|",
    ])
    base_cost_a = aa.get("baseline_unit_cost_cny")
    for pr in primary_proposals:
        u_str = (
            f"{round(float(base_cost_a) * float(pr.get('proposal_net_saving_pct', 0.0)), 2):,.2f}"
            if (cost_mode in TRACK_A_MODES and base_cost_a is not None)
            else "待采购提供基准单价后核算"
        )
        lt_val = pr.get("lead_time_months")
        lt_str = f"{float(lt_val):.1f}" if lt_val is not None else "待核定"
        lines.append(
            f"| `{_md_cell(pr['proposal_code'])}` | {_md_cell(pr.get('component_names') or component_name)} | "
            f"{_md_cell(pr.get('part_names') or component_name)} | {_md_cell(pr.get('core_content') or '')} | "
            f"{float(pr.get('proposal_net_saving_pct', 0.0) or 0.0)*100:.2f}% | {u_str} | "
            f"{float(pr.get('total_bc_cny', 0.0) or 0.0):,.2f} | {lt_str} | "
            f"{_md_cell(pr.get('risk_and_validation') or '')} | {_md_cell(pr.get('offsetting_summary') or '')} |  | "
            f"{_md_cell(pr.get('remark_text') or '')} |"
        )

    lines.extend([
        "",
        "---",
        "",
        "## 附录：VAVE 全量过程与证据溯源台账",
        f"- **成本模式 / ROI 轨道**：`{cost_mode}` / `{dts.get('roi_track', 'TRACK_B')}` ｜ 未去重线性和（审计）：`{pm.get('linear_sum_saving_pct', 0.0)*100:.2f}%`",
        f"- **冻结评价权重**：降本 `{weights[0]*100:.0f}%` / 风控 `{weights[1]*100:.0f}%` / 投资 `{weights[2]*100:.0f}%` / 周期 `{weights[3]*100:.0f}%` / DFMA `{weights[4]*100:.0f}%` ｜ 基线对照：`BASELINE = 3.00`",
        f"- **过程隔离索引**：已严格排除 `REJECT` `{len(rejected_ids)}` 条 `{rejected_ids}` 与 `DROP` `{len(dropped_ids)}` 条 `{dropped_ids}`；全量过程档案留存 `{os.path.abspath(run_dir)}\\P4`",
        "",
        "| 提案包编号 | 创意编号 | 来源方法论 | 降本方案摘要 | 降本 | 风控 | 投资 | 周期 | DFMA | 加权总分 | 相对基准Δ | 入围状态 | 组件层级路径 (L1→L2→L3→...) | 关联fmea_id | 潜在失效模式 | 失效后果链(FAST Why) | S/O/D | 基线RPN | 门禁等级 | VAVE变更强制风控要求 | 证据来源 | 激活黄签 | 优化层级 | 预估降幅% | 单车降本(CNY) | 互斥组/组合选择状态 | 伴随增本对冲风险 | 降幅推导算式(CALC) | B+C分项投入与数据来源核实 |",
        "|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|",
    ])
    for r in shortlisted_rows:
        s = r["scores"]
        ys_str = ", ".join(r["merged_yellow_signs"]) or "—"
        u_disp = r.get("unit_saving_display")
        u_str = f"{u_disp:,.2f}" if isinstance(u_disp, (int, float)) else str(u_disp)
        bc_cell = f"B={float(r.get('tooling_b_cny') or 0.0):,.2f} / C={float(r.get('validation_c_cny') or 0.0):,.2f} CNY｜[{r.get('bc_cost_grade', 'ESTIMATED_ENGINEERING')}] {r.get('bc_cost_source', '')}"
        lines.append(
            f"| `{_md_cell(r['proposal_code'])}` | `{_md_cell(r['idea_id'])}` | {_md_cell(r['source_method'])} | "
            f"{_md_cell(r['summary'])} | {s[0]} | {s[1]} | {s[2]} | {s[3]} | {s[4]} | **{r['weighted_score']:.2f}** | "
            f"{r['delta_vs_baseline']:+.2f} | {_md_cell(r.get('final_status_label') or r['final_decision'])} | "
            f"{_md_cell(r['component_hierarchy_text'])} | `{_md_cell(r['fmea_id_text'])}` | "
            f"{_md_cell(r['failure_mode_text'])} | {_md_cell(r['why_chain_text'])} | "
            f"`{_md_cell(r['sod_text'])}` | **{_md_cell(r['rpn_value'])}** | {_md_cell(r['gate_text'])} | "
            f"{_md_cell(r['risk_req_text'])} | `{_md_cell(r['merged_evidence_source'])}` | `{_md_cell(ys_str)}` | "
            f"{_md_cell(r['optimization_level'])} | {float(r.get('estimated_saving_pct', 0.0))*100:.2f}% | "
            f"{_md_cell(u_str)} | `{_md_cell(r.get('mutex_status', '独立(主推)'))}` | {_md_cell(r.get('offsetting_cost_risk', '—'))} | "
            f"`{_md_cell(r.get('saving_derivation') or '—')}` | {_md_cell(bc_cell)} |"
        )

    lines.extend([
        "",
        "### 激活诚实黄签总清单",
        f"- {', '.join(f'`{y}`' for y in all_ys) if all_ys else '无'}",
    ])
    with open(md_path, "w", encoding="utf-8") as fp:
        fp.write("\n".join(lines) + "\n")


def sync_final_deliverables_with_p5(run_dir: str, p5_report: Dict[str, Any]) -> Dict[str, Any]:
    """
    P5 完成终裁后权威回写 outputs/final/ 成对交付物（.xlsx 与 .md），彻底消除 P4_PREVIEW_PENDING_P5，
    且不修改 P4/final_manifest.json 等上游已验签过程产物以维持 SHA-256 血缘完整。
    """
    with open(os.path.join(run_dir, "P0", "input_snapshot.json"), "r", encoding="utf-8") as fp:
        snapshot = json.load(fp)
    with open(os.path.join(run_dir, "P1", "p1_cost_baseline.json"), "r", encoding="utf-8") as fp:
        p1 = json.load(fp)
    with open(os.path.join(run_dir, "P4", "p4_merged_shortlist.json"), "r", encoding="utf-8") as fp:
        p4_short = json.load(fp)
    with open(os.path.join(run_dir, "P4", "p4_fmea_baseline.json"), "r", encoding="utf-8") as fp:
        p4_fmea = json.load(fp)
    with open(os.path.join(run_dir, "P4", "final_manifest.json"), "r", encoding="utf-8") as fp:
        manifest = json.load(fp)

    prop_pkg_overrides: Dict[str, Any] = {}
    p4_inp_path = os.path.join(run_dir, "P4", "p4_input.json")
    if os.path.isfile(p4_inp_path):
        try:
            with open(p4_inp_path, "r", encoding="utf-8") as fp:
                prop_pkg_overrides = json.load(fp).get("proposal_packages", {}) or {}
        except Exception:
            prop_pkg_overrides = {}

    fx_usd_cny = float(p5_report.get("fx_usd_cny") or manifest.get("fx_usd_cny") or DEFAULT_FX_USD_CNY)
    shortlisted_rows = list(p4_short.get("shortlisted", []))
    baseline_row = dict(p4_short.get("baseline", {}))
    weights = list(p4_short.get("weights", FROZEN_WEIGHTS))
    cost_mode = str(p5_report.get("cost_mode") or p1.get("cost_mode", "COST_L3")).strip()
    assy_no = str(manifest.get("assembly_part_no") or p1.get("assembly_part_no"))
    component_name = str(manifest.get("component_name") or assy_no)
    version = str(manifest.get("version") or "v1.0")
    rejected_ids = list(manifest.get("excluded_reject_ids", []))
    dropped_ids = list(manifest.get("excluded_drop_ids", []))

    fmea_by_id = {fm["fmea_id"]: fm for fm in p4_fmea.get("fmea_rows", [])}
    linked_fmeas_all: List[Dict[str, Any]] = []
    seen_fm: Set[str] = set()
    for r in shortlisted_rows:
        for fid in r.get("linked_fmea_ids", []):
            if fid in fmea_by_id and fid not in seen_fm:
                seen_fm.add(fid)
                linked_fmeas_all.append(fmea_by_id[fid])

    synced_dts = json.loads(json.dumps(p5_report, ensure_ascii=False))
    synced_dts["source_stage"] = "P5_FINALIZED"
    prop_status_by_code: Dict[str, str] = {}
    for pr in synced_dts.get("proposals", []):
        pr["offsetting_cost_risks"] = [
            normalize_currency_to_cny(rk, fx_usd_cny) for rk in pr.get("offsetting_cost_risks", [])
        ]
        mg = str(pr.get("mutex_group", "") or "").strip()
        st = str(pr.get("selection_status", "PRIMARY_SELECTED"))
        prop_status_by_code[pr["proposal_code"]] = (
            f"{mg}(主推)" if (mg and st == "PRIMARY_SELECTED") else (f"{mg}(HOLD备选)" if mg else "独立(主推)")
        )
    for r in shortlisted_rows:
        r["mutex_status"] = prop_status_by_code.get(r["proposal_code"], "独立(主推)")

    _enrich_proposals_for_human_view(
        proposals=synced_dts.get("proposals", []),
        shortlisted_rows=shortlisted_rows,
        snapshot=snapshot,
        p1=p1,
        cost_mode=cost_mode,
        prop_pkg_overrides=prop_pkg_overrides,
        fx_usd_cny=fx_usd_cny,
    )

    xlsx_path = manifest["deliverables"]["xlsx"]
    md_path = manifest["deliverables"]["md"]
    export_final_xlsx(
        xlsx_path=xlsx_path,
        assy_no=assy_no,
        component_name=component_name,
        version=version,
        cost_mode=cost_mode,
        weights=weights,
        baseline_row=baseline_row,
        shortlisted_rows=shortlisted_rows,
        linked_fmeas=linked_fmeas_all,
        rejected_ids=rejected_ids,
        dropped_ids=dropped_ids,
        run_dir=run_dir,
        dual_track_summary=synced_dts,
    )
    export_final_md(
        md_path=md_path,
        assy_no=assy_no,
        component_name=component_name,
        version=version,
        cost_mode=cost_mode,
        weights=weights,
        baseline_row=baseline_row,
        shortlisted_rows=shortlisted_rows,
        rejected_ids=rejected_ids,
        dropped_ids=dropped_ids,
        run_dir=run_dir,
        dual_track_summary=synced_dts,
    )
    return {
        "xlsx": xlsx_path,
        "md": md_path,
        "p5_synced": True,
        "synced_at": _now_iso(),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="VAVE P4 evaluator and merged final exporter")
    parser.add_argument("--run-dir", required=True)
    parser.add_argument("--p4-input", required=True)
    parser.add_argument("--final-dir", default="outputs/final")
    parser.add_argument("--date-str", default=None, help="Optional YYYYMMDD override")
    parser.add_argument("--fx-usd-cny", type=float, default=DEFAULT_FX_USD_CNY)
    parser.add_argument("--p5-roi", default=None, help="Optional P5 ROI JSON for Sheet 1 sync")
    args = parser.parse_args()

    try:
        manifest = run_p4(
            args.run_dir,
            args.p4_input,
            args.final_dir,
            date_str=args.date_str,
            fx_usd_cny=args.fx_usd_cny,
            p5_roi_path=args.p5_roi,
        )
    except Exception as exc:
        print(f"BLOCKED/ERROR: {exc}")
        return 2

    print(
        f"PASS: P4 exported {manifest['final_shortlisted_count']} shortlisted ideas "
        f"(excluded {manifest['excluded_reject_count']} REJECT, {manifest['excluded_drop_count']} DROP) "
        f"to {manifest['deliverables']['xlsx']}"
    )
    return 0


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
