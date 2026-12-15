# -*- coding: utf-8 -*-
"""
VAVE 全链路硬性防污染与单向哈希门禁公共护栏模块。
- 路径隔离校验：严禁读取 outputs/final/ 历史终版或跨 run_id 读取 outputs/audit_trail/<other_run_id>/
- 哈希血缘校验证：上游 gate_report.json == PASS 且 run_id / input_sha256 / artifact_hashes 全部匹配，截断未验签草稿
- 污染泄露扫描：检测跨项目件号、SOP 示例专属术语与历史路径泄露
"""

from __future__ import annotations

import hashlib
import json
import os
import re
from typing import Any, Dict, List, Optional, Set

WORKSPACE_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", "..", ".."))

PHASE_ARTIFACTS: Dict[str, List[str]] = {
    "P0": ["input_snapshot.json", "p0_inspection.json"],
    "P1": ["p1_cost_baseline.json", "p1_cost_baseline.md"],
    "P2": ["p2a_functions.json", "p2b_scoring.json", "p2c_value_matrix.json", "p2d_fast.json", "p2d_fast.md"],
    "P3": [
        "p3_1_first_principles.json",
        "p3_2_triz.json",
        "p3_3_benchmark.json",
        "p3_4_dfma_ecrs.json",
        "p3_5_material_bop.json",
        "p3_6_convergence_pool.json",
        "p3_6_convergence_pool.md",
    ],
    "P4": [
        "p4_full_evaluation_incl_reject.json",
        "p4_fmea_baseline.json",
        "p4_merged_shortlist.json",
    ],
    "P5": [
        "p5_roi_decision.json",
        "p5_roi_decision.md",
    ],
}

PHASE_INPUT_FILES: Dict[str, List[str]] = {
    "P2": ["p2_input.json", "_p2_input.json"],
    "P3": ["p3_input.json", "_p3_input.json"],
    "P4": ["p4_input.json", "_p4_input.json"],
    "P5": ["p5_input.json", "_p5_input.json"],
}

PHASE_OPTIONAL_ARTIFACTS: Dict[str, List[str]] = {
    "P4": ["final_manifest.json"],
    "P5": ["target_gap_report.md"],
}

FINGERPRINT_PATH = os.path.abspath(
    os.path.join(os.path.dirname(__file__), "..", "references", "historical_fingerprints.json")
)


def _load_fingerprints() -> Dict[str, Any]:
    if not os.path.isfile(FINGERPRINT_PATH):
        raise FileNotFoundError(f"Missing historical_fingerprints.json at {FINGERPRINT_PATH}")
    with open(FINGERPRINT_PATH, "r", encoding="utf-8") as fp:
        return json.load(fp)

AUDIT_PATH_RE = re.compile(r"audit_trail[\\/]+([^\s\"'`,;|\]\)]+)")


def compute_file_sha256(path: str) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fp:
        for chunk in iter(lambda: fp.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _is_subpath(child: str, parent: str) -> bool:
    c = os.path.normcase(os.path.abspath(child))
    p = os.path.normcase(os.path.abspath(parent))
    try:
        return os.path.commonpath([c, p]) == p
    except ValueError:
        return False


def verify_run_path_isolation(run_dir: str, candidate_path: str, label: str = "input") -> None:
    """严禁读取 outputs/final/ 历史终版或跨 run_id 读取其他历史 outputs/audit_trail/ 文件。"""
    if not candidate_path:
        return
    run_abs = os.path.abspath(run_dir)
    cand_abs = os.path.abspath(candidate_path)

    final_root = os.path.join(WORKSPACE_ROOT, "outputs", "final")
    if _is_subpath(cand_abs, final_root):
        raise RuntimeError(
            f"CONTAMINATION_BLOCKED: 参数 {label} 指向历史终版区 {cand_abs}，严禁读取 outputs/final/ 产物！"
        )

    is_shared_sprint_fixture = (
        label == "input"
        and cand_abs.lower().endswith(".xlsx")
        and bool(run_dir)
        and os.path.normcase(os.path.dirname(cand_abs)) == os.path.normcase(os.path.dirname(run_abs))
        and os.path.basename(os.path.dirname(cand_abs)).startswith("_")
        and not os.path.isfile(os.path.join(os.path.dirname(cand_abs), "pipeline_state.json"))
    )

    audit_root = os.path.join(WORKSPACE_ROOT, "outputs", "audit_trail")
    if _is_subpath(cand_abs, audit_root) and not _is_subpath(cand_abs, run_abs) and not is_shared_sprint_fixture:
        raise RuntimeError(
            f"CONTAMINATION_BLOCKED: 参数 {label} 越界读取其他运行目录 {cand_abs}，严禁跨 run_id 污染！"
        )

    run_parent = os.path.dirname(run_abs)
    if os.path.basename(os.path.normpath(run_parent)).lower() == "audit_trail":
        if _is_subpath(cand_abs, run_parent) and not _is_subpath(cand_abs, run_abs) and not is_shared_sprint_fixture:
            raise RuntimeError(
                f"CONTAMINATION_BLOCKED: 参数 {label} 越界读取其他运行目录 {cand_abs}，严禁跨 run_id 污染！"
            )


def collect_phase_artifact_hashes(run_dir: str, phase: str) -> Dict[str, str]:
    hashes: Dict[str, str] = {}
    for fname in PHASE_ARTIFACTS.get(phase, []) + PHASE_OPTIONAL_ARTIFACTS.get(phase, []):
        rel_p = f"{phase}/{fname}"
        abs_p = os.path.join(run_dir, phase, fname)
        if os.path.isfile(abs_p):
            hashes[rel_p] = compute_file_sha256(abs_p)
    return hashes


def collect_phase_input_hashes(run_dir: str, phase: str) -> Dict[str, str]:
    hashes: Dict[str, str] = {}
    for fname in PHASE_INPUT_FILES.get(phase, []):
        rel_p = f"{phase}/{fname}"
        abs_p = os.path.join(run_dir, phase, fname)
        if os.path.isfile(abs_p):
            hashes[rel_p] = compute_file_sha256(abs_p)
    return hashes


def collect_final_deliverable_hashes(run_dir: str, phase: str) -> Dict[str, str]:
    hashes: Dict[str, str] = {}
    if phase == "P4":
        man_p = os.path.join(run_dir, "P4", "final_manifest.json")
        if os.path.isfile(man_p):
            with open(man_p, "r", encoding="utf-8") as fp:
                deliv = json.load(fp).get("deliverables", {})
            for k in ("xlsx", "md"):
                p = deliv.get(k)
                if p and os.path.isfile(p):
                    hashes[os.path.basename(p)] = compute_file_sha256(p)
    elif phase == "P5":
        p5_p = os.path.join(run_dir, "P5", "p5_roi_decision.json")
        if os.path.isfile(p5_p):
            with open(p5_p, "r", encoding="utf-8") as fp:
                deliv = json.load(fp).get("synced_final_deliverables", {})
            for k in ("xlsx", "md"):
                p = deliv.get(k) or deliv.get(f"{k}_path")
                if p and os.path.isfile(p):
                    hashes[os.path.basename(p)] = compute_file_sha256(p)
    return hashes


def verify_upstream_gate_integrity(run_dir: str, prev_phase: str) -> Dict[str, Any]:
    """校验上一阶段 gate_report.json == PASS、run_id/input_sha256 一致、未触发熔断且全部上游必备工件 SHA-256 未被篡改。"""
    state_p = os.path.join(run_dir, "pipeline_state.json")
    st: Optional[Dict[str, Any]] = None
    if os.path.isfile(state_p):
        with open(state_p, "r", encoding="utf-8") as fp:
            st = json.load(fp)
        if st.get("status") in ("CIRCUIT_BREAKER_TRIPPED", "LOOP_CIRCUIT_BREAKER", "BLOCKED"):
            raise RuntimeError(
                f"CIRCUIT_BREAKER_LOCKED: pipeline_state.json 当前状态为 {st.get('status')}，严禁绕过熔断继续推进下游！"
            )

    gp = os.path.join(run_dir, prev_phase, "gate_report.json")
    if not os.path.exists(gp):
        raise RuntimeError(f"BLOCKED: 缺少 {prev_phase}/gate_report.json，禁止跳步执行！")
    with open(gp, "r", encoding="utf-8") as fp:
        gate = json.load(fp)
    if gate.get("status") != "PASS":
        raise RuntimeError(f"BLOCKED: {prev_phase} 门禁为 {gate.get('status')}，禁止推进！")

    expected_run_id = os.path.basename(os.path.normpath(run_dir))
    gate_run_id = str(gate.get("run_id") or "").strip()
    if not gate_run_id or gate_run_id != expected_run_id:
        raise RuntimeError(
            f"INTEGRITY_VIOLATION: {prev_phase}/gate_report.json 的 run_id={gate.get('run_id')!r} 缺失或与 {expected_run_id!r} 不符！"
        )

    art_hashes = gate.get("artifact_hashes")
    if not isinstance(art_hashes, dict) or not art_hashes:
        raise RuntimeError(
            f"CONTAMINATION_BLOCKED: {prev_phase}/gate_report.json 缺少有效的非空 artifact_hashes，禁止空哈希绕过完整性校验！"
        )
    required_rels = [f"{prev_phase}/{fn}" for fn in PHASE_ARTIFACTS.get(prev_phase, [])]
    missing_rels = [rp for rp in required_rels if rp not in art_hashes]
    if missing_rels:
        raise RuntimeError(
            f"CONTAMINATION_BLOCKED: {prev_phase}/gate_report.json 遗漏必备产物哈希 {missing_rels}，禁止推进！"
        )

    for rel_p, exp_hash in art_hashes.items():
        abs_p = os.path.join(run_dir, rel_p.replace("/", os.sep))
        if not os.path.isfile(abs_p):
            raise RuntimeError(
                f"CONTAMINATION_BLOCKED: 上游已签发产物 {rel_p} 丢失，禁止在无完整基线下推进！"
            )
        actual_hash = compute_file_sha256(abs_p)
        if actual_hash != exp_hash:
            raise RuntimeError(
                f"CONTAMINATION_BLOCKED: 上游已签发产物 {rel_p} 哈希不匹配（存在未验签草稿/被篡改），禁止流入下游！"
            )

    in_hashes = gate.get("upstream_input_hashes")
    if isinstance(in_hashes, dict):
        for rel_p, exp_hash in in_hashes.items():
            abs_p = os.path.join(run_dir, rel_p.replace("/", os.sep))
            if not os.path.isfile(abs_p) or compute_file_sha256(abs_p) != exp_hash:
                raise RuntimeError(
                    f"CONTAMINATION_BLOCKED: 上游输入 JSON {rel_p} 在 QA 验签后被篡改，禁止流入下游！"
                )

    gate_in_sha = str(gate.get("input_sha256") or "").strip()
    if not gate_in_sha:
        raise RuntimeError(
            f"INTEGRITY_VIOLATION: {prev_phase}/gate_report.json 缺少 input_sha256，禁止跳过源输入锁定！"
        )
    snap_p = os.path.join(run_dir, "P0", "input_snapshot.json")
    if os.path.isfile(snap_p):
        with open(snap_p, "r", encoding="utf-8") as fp:
            snap_sha = str(json.load(fp).get("input_sha256") or "").strip()
        if not snap_sha or gate_in_sha != snap_sha:
            raise RuntimeError(
                f"CONTAMINATION_BLOCKED: {prev_phase}/gate_report.json 的 input_sha256 与 P0/input_snapshot.json 不一致！"
            )
    if st is not None:
        st_sha = str(st.get("input_sha256") or "").strip()
        if not st_sha or gate_in_sha != st_sha:
            raise RuntimeError(
                "CONTAMINATION_BLOCKED: 上游 gate_report.json 绑定的 input_sha256 与 pipeline_state.json 不一致！"
            )
    return gate


def verify_full_upstream_chain(run_dir: str, target_phase: str) -> List[Dict[str, Any]]:
    """逐级校验从 P0 到 target_phase 前置所有已完成阶段的 gate 完整性，防跨级篡改。"""
    order = ["P0", "P1", "P2", "P3", "P4", "P5"]
    if target_phase not in order:
        raise ValueError(f"Invalid target phase: {target_phase}")
    idx = order.index(target_phase)
    reports: List[Dict[str, Any]] = []
    for ph in order[:idx]:
        reports.append(verify_upstream_gate_integrity(run_dir, ph))
    return reports


def _token_present(text: str, token: str) -> bool:
    pat = re.compile(rf"(?<![A-Za-z0-9_.\-]){re.escape(token)}(?![A-Za-z0-9_.\-])")
    return bool(pat.search(text))


def scan_contamination(
    run_dir: str,
    phase: str,
    payload_texts: List[str],
    current_bom_snapshot: Dict[str, Any],
    current_context: Optional[Dict[str, Any]] = None,
) -> List[str]:
    """
    扫描阶段输出文本是否混入：
    1) 其他历史项目件号（静态示例件号库 + 同级 audit_trail 动态总成件号）
    2) SOP 门锁示例专属术语与无关法规代号（仅当当前研究对象不涉门锁时触发）
    3) 跨 run_id 审计路径或旧版历史交付文件名引用
    """
    hits: List[str] = []
    joined = "\n".join(str(t or "") for t in payload_texts)
    if not joined.strip():
        return hits

    current_run_id = os.path.basename(os.path.normpath(run_dir))
    bom_rows = current_bom_snapshot.get("bom_rows", [])
    current_parts: Set[str] = set()
    header_chunks: List[str] = []
    for r in bom_rows:
        pno = str(r.get("part_no", "")).strip()
        ppno = str(r.get("parent_part_no", "")).strip()
        if pno:
            current_parts.add(pno)
        if ppno and ppno not in ("—", "-"):
            current_parts.add(ppno)
        header_chunks.extend([
            str(r.get("module", "")),
            str(r.get("part_name", "")),
            str(r.get("function_hint", "")),
        ])
    if current_context:
        header_chunks.extend([
            str(current_context.get("target_object", "")),
            str(current_context.get("mandatory_redlines", "")),
        ])
    current_header_text = " ".join(header_chunks)

    fp_data = _load_fingerprints()
    hist_parts: Set[str] = set(fp_data.get("historical_part_numbers", []))

    # 1. Externalized historical / example part numbers (excluding current BOM parts)
    for hp in sorted(hist_parts - current_parts):
        if _token_present(joined, hp):
            hits.append(f"[{phase}] 疑似混入历史示例件号: {hp}")

    # 2. Dynamic cross-run target assembly IDs from sibling audit_trail runs
    run_abs = os.path.abspath(run_dir)
    run_parent = os.path.dirname(run_abs)
    if os.path.basename(os.path.normpath(run_parent)).lower() == "audit_trail" and os.path.isdir(run_parent):
        for sib in os.listdir(run_parent):
            if sib == current_run_id or sib.startswith("_"):
                continue
            insp_p = os.path.join(run_parent, sib, "P0", "p0_inspection.json")
            if os.path.isfile(insp_p):
                try:
                    with open(insp_p, "r", encoding="utf-8") as fp:
                        sib_assy = str(json.load(fp).get("target_assembly", "") or "").strip()
                    if sib_assy and sib_assy not in current_parts and _token_present(joined, sib_assy):
                        hits.append(f"[{phase}] 疑似混入其他运行({sib})总成件号: {sib_assy}")
                except Exception as exc:
                    hits.append(f"[{phase}] 读取同级运行({sib}) P0 工件异常(严禁静默跳过): {exc}")

    # 3. Externalized domain fingerprint & feature-anchored anti-plagiarism
    source_blob_upper = " ".join([
        current_header_text,
        *[
            f"{r.get('material_grade', '')} {r.get('finish_intent', '')} {r.get('note', '')}"
            for r in bom_rows
        ],
    ]).upper()
    header_upper = current_header_text.upper()
    for prof in fp_data.get("domain_profiles", []):
        dom_kws = [str(k).upper() for k in prof.get("domain_keywords", [])]
        in_domain = any(kw in header_upper for kw in dom_kws)
        if not in_domain:
            for term in prof.get("example_terms", []):
                if term in joined:
                    hits.append(f"[{phase}] 疑似混入示例领域({prof.get('domain_id')})专属术语: {term}")
        else:
            for term, anchor_tokens in (prof.get("feature_anchors") or {}).items():
                if term in joined and not any(str(tok).upper() in source_blob_upper for tok in anchor_tokens):
                    hits.append(f"[{phase}] 当前BOM/约束不含特征({anchor_tokens[0]})却疑似抄袭示例术语: {term}")
        for btok in prof.get("context_bound_tokens", []):
            if btok not in current_header_text and btok in joined:
                hits.append(f"[{phase}] 当前约束未含 {btok}，疑似混入示例法规引用: {btok}")

    # 4. Cross-run audit_trail path leaks or legacy final deliverable reference
    audit_root = os.path.join(WORKSPACE_ROOT, "outputs", "audit_trail")
    for raw_sub in AUDIT_PATH_RE.findall(joined):
        sub_norm = raw_sub.replace("\\\\", os.sep).replace("\\", os.sep).replace("/", os.sep).strip(os.sep)
        cand_p = os.path.normpath(os.path.join(audit_root, sub_norm))
        if not _is_subpath(cand_p, run_abs):
            hits.append(f"[{phase}] 产物引用了跨运行路径 audit_trail/{sub_norm}")
    for leg_tok in fp_data.get("legacy_deliverable_tokens", []):
        if leg_tok in joined:
            hits.append(f"[{phase}] 产物残存旧版交付文件名 {leg_tok}")

    return sorted(set(hits))
