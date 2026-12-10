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

PHASE_OPTIONAL_ARTIFACTS: Dict[str, List[str]] = {
    "P4": ["final_manifest.json"],
    "P5": ["target_gap_report.md"],
}

LATCH_FEATURE_ANCHORS: Dict[str, Tuple[str, ...]] = {
    "护盖激光Logo": ("激光", "LOGO"),
    "3×M6冻结硬点": ("3×M6", "3XM6"),
    "12V直流闭锁电机": ("12V",),
    "包胶降噪棘轮": ("包胶",),
    "啮合棘爪": ("棘爪",),
}

KNOWN_HISTORICAL_PARTS: Set[str] = {
    "ASSY-ELATCH-01",
    "SUB-LATCH-MECH-01",
    "SUB-LATCH-ACT-01",
    "SUB-LATCH-HSG-01",
    "CMP-LATCH-FRAME-01",
    "CMP-LATCH-CATCH-01",
    "CMP-LATCH-PAWL-01",
    "CMP-LATCH-LEVER-01",
    "CMP-LATCH-PIN-01",
    "CMP-LATCH-SPR-01",
    "CMP-LATCH-WORM-01",
    "CMP-LATCH-GEAR-01",
    "CMP-LATCH-CAM-01",
    "CMP-LATCH-ACT-BRKT-01",
    "CMP-LATCH-HSG-BASE-01",
    "CMP-LATCH-HSG-COV-01",
    "CMP-LATCH-BUSBAR-01",
    "CMP-LATCH-SEAL-01",
    "BOP-LATCH-MOTOR-01",
    "BOP-LATCH-SCR-01",
    "BOP-LATCH-SW-01",
    "BOP-LATCH-CONN-01",
    "ASSY-ACCORD-FSUSP-01",
    "CMP-FSUSP-KFRAME-01",
    "CMP-FSUSP-UCA-01",
    "CMP-FSUSP-LCA-01",
    "CMP-FSUSP-KNUCKLE-01",
    "CMP-FSUSP-STAB-01",
    "K15081.50.1.5100",
    "K15081.50.1.0306",
    "K15081.50.1.0307",
    "K15081.50.1.0308",
    "K15081.50.1.0309",
    "K15081.50.6.0305",
    "ASSY-SEAT-BRKT-01",
    "ASSY-DOOR-HINGE-01",
    "ASSY-DOOR-LATCH-01",
}

LATCH_EXAMPLE_TERMS: List[str] = [
    "电动门锁",
    "啮合棘爪",
    "包胶降噪棘轮",
    "12V直流闭锁电机",
    "护盖激光Logo",
    "3×M6冻结硬点",
]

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


def verify_upstream_gate_integrity(run_dir: str, prev_phase: str) -> Dict[str, Any]:
    """校验上一阶段 gate_report.json == PASS、run_id 一致且全部上游必备工件 SHA-256 存在且未被篡改。"""
    gp = os.path.join(run_dir, prev_phase, "gate_report.json")
    if not os.path.exists(gp):
        raise RuntimeError(f"BLOCKED: 缺少 {prev_phase}/gate_report.json，禁止跳步执行！")
    with open(gp, "r", encoding="utf-8") as fp:
        gate = json.load(fp)
    if gate.get("status") != "PASS":
        raise RuntimeError(f"BLOCKED: {prev_phase} 门禁为 {gate.get('status')}，禁止推进！")

    expected_run_id = os.path.basename(os.path.normpath(run_dir))
    if gate.get("run_id") and gate.get("run_id") != expected_run_id:
        raise RuntimeError(
            f"CONTAMINATION_BLOCKED: {prev_phase}/gate_report.json 的 run_id={gate.get('run_id')} 与当前 {expected_run_id} 不符！"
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

    state_p = os.path.join(run_dir, "pipeline_state.json")
    if os.path.isfile(state_p) and gate.get("input_sha256"):
        with open(state_p, "r", encoding="utf-8") as fp:
            st = json.load(fp)
        if st.get("input_sha256") and gate["input_sha256"] != st["input_sha256"]:
            raise RuntimeError(
                "CONTAMINATION_BLOCKED: 上游 gate_report.json 绑定的 input_sha256 与当前运行输入文件不一致！"
            )
    return gate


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

    # 1. Static known historical / example part numbers (excluding current BOM parts)
    for hp in sorted(KNOWN_HISTORICAL_PARTS - current_parts):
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
                except Exception:
                    pass

    # 3. Domain-specific example terms & same-domain feature-anchored anti-plagiarism
    is_latch_domain = ("门锁" in current_header_text) or ("LATCH" in current_header_text.upper())
    is_legacy_elatch_template = "ASSY-ELATCH-01" in current_parts
    source_blob_upper = " ".join([
        current_header_text,
        *[
            f"{r.get('material_grade', '')} {r.get('finish_intent', '')} {r.get('note', '')}"
            for r in bom_rows
        ],
    ]).upper()
    if not is_latch_domain:
        for term in LATCH_EXAMPLE_TERMS:
            if term in joined:
                hits.append(f"[{phase}] 疑似混入门锁示例专属术语: {term}")
        if "GB15086" not in current_header_text and "GB15086" in joined:
            hits.append(f"[{phase}] 当前约束未含 GB15086，疑似混入门锁法规引用: GB15086")
    elif not is_legacy_elatch_template:
        for term, anchor_tokens in LATCH_FEATURE_ANCHORS.items():
            if term in joined and not any(tok in source_blob_upper for tok in anchor_tokens):
                hits.append(f"[{phase}] 同域新门锁项目源BOM/约束不含特征({anchor_tokens[0]})却混入示例术语: {term}")
        if "GB15086" not in current_header_text and "GB15086" in joined:
            hits.append(f"[{phase}] 当前门锁项目约束未含 GB15086，疑似混入示例法规引用: GB15086")

    # 4. Cross-run audit_trail path leaks or legacy final deliverable reference
    audit_root = os.path.join(WORKSPACE_ROOT, "outputs", "audit_trail")
    for raw_sub in AUDIT_PATH_RE.findall(joined):
        sub_norm = raw_sub.replace("\\\\", os.sep).replace("\\", os.sep).replace("/", os.sep).strip(os.sep)
        cand_p = os.path.normpath(os.path.join(audit_root, sub_norm))
        if not _is_subpath(cand_p, run_abs):
            hits.append(f"[{phase}] 产物引用了跨运行路径 audit_trail/{sub_norm}")
    if "P4_Final_Evaluation_and_FMEA" in joined:
        hits.append(f"[{phase}] 产物残存旧版交付文件名 P4_Final_Evaluation_and_FMEA")

    return sorted(set(hits))
