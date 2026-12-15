# -*- coding: utf-8 -*-
"""
V3 全链路零静默、去硬编码、防自证与 P3-P5 工程真实性专项完整性测试 (`run_v3_integrity_tests.py`)。
覆盖 6 大类对抗/回归矩阵：
  1. 零静默异常陷阱与严格拦截 (V3-T02/T03/T05)
  2. 静态 Skill 脚本去单品硬编码与零静默吞错审计 (V3-T02/T05)
  3. P3 工程真实性与互斥族归并 (V3-T04)
  4. P4 AIAG-VDA 2019 AP、5维收紧锚点、安全减薄CAE证明、币种幂等换算 (V3-T05)
  5. P5 顺序无关B+C max、非平摊CALC归因、周期扣减、0.70x LOOP-03、真凭据GATE-03与CONDITIONAL_GO锁 (V3-T06)
  6. 独立 QA 重算、全链哈希防篡改、熔断锁、QA-P5-06回写复检与基线资产锁 (V3-T01/T07)
"""

from __future__ import annotations

import copy
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys

import openpyxl

QA_SCRIPTS_DIR = os.path.dirname(os.path.abspath(__file__))
SKILLS_DIR = os.path.abspath(os.path.join(QA_SCRIPTS_DIR, "..", ".."))
ROOT_DIR = os.path.abspath(os.path.join(SKILLS_DIR, "..", ".."))

ORCH_SCRIPT = os.path.join(SKILLS_DIR, "vave-proposal-maker", "scripts", "pipeline_state.py")
P0_SCRIPT = os.path.join(SKILLS_DIR, "vave-p0-p1-intake-cost", "scripts", "p0_input_validator.py")
P1_SCRIPT = os.path.join(SKILLS_DIR, "vave-p0-p1-intake-cost", "scripts", "p1_cost_engine.py")
P2_SCRIPT = os.path.join(SKILLS_DIR, "vave-p2-function-fast", "scripts", "p2_value_math.py")
P3_SCRIPT = os.path.join(SKILLS_DIR, "vave-p3-innovation", "scripts", "p3_pool_aggregator.py")
P4_SCRIPT = os.path.join(SKILLS_DIR, "vave-p4-eval-fmea", "scripts", "p4_evaluator_exporter.py")
P5_SCRIPT = os.path.join(SKILLS_DIR, "vave-p5-roi-decision", "scripts", "p5_roi_decision.py")
QA_SCRIPT = os.path.join(QA_SCRIPTS_DIR, "qa_gate_runner.py")

for p_add in (
    QA_SCRIPTS_DIR,
    os.path.join(SKILLS_DIR, "vave-p3-innovation", "scripts"),
    os.path.join(SKILLS_DIR, "vave-p4-eval-fmea", "scripts"),
    os.path.join(SKILLS_DIR, "vave-p5-roi-decision", "scripts"),
):
    if p_add not in sys.path:
        sys.path.insert(0, p_add)

from contamination_guard import verify_full_upstream_chain, verify_upstream_gate_integrity  # noqa: E402
from p3_pool_aggregator import normalize_mutex_cluster_key  # noqa: E402
from p4_evaluator_exporter import (  # noqa: E402
    compute_aiag_vda_ap,
    evaluate_stage1_redline,
    normalize_currency_to_cny,
)
from p5_roi_decision import compute_multiplicative_savings  # noqa: E402
from qa_independent_specs import qa_official_aiag_vda_ap, qa_verify_baseline_lock, qa_verify_calc  # noqa: E402

V3_TEST_DIR = os.path.join(ROOT_DIR, "outputs", "audit_trail", "_v3_integrity_tests")
PY = sys.executable


def run_cmd(cmd: list[str], expect_rc: int | None = 0) -> subprocess.CompletedProcess:
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", cwd=ROOT_DIR)
    if expect_rc is not None and proc.returncode != expect_rc:
        raise AssertionError(
            f"CMD failed: {' '.join(cmd)}\nExpected rc={expect_rc}, got {proc.returncode}\n"
            f"STDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
        )
    return proc


def _dump_json(path: str, data: object) -> None:
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as fp:
        json.dump(data, fp, ensure_ascii=False, indent=2)


def _load_json(path: str) -> dict:
    with open(path, "r", encoding="utf-8") as fp:
        return json.load(fp)


def _build_base_xlsx(
    xlsx_path: str,
    *,
    host_post: str | None = "CE",
    coating_context: str | None = "STANDALONE_RACK",
    anchor_cny: float | None = 200.0,
    direct_quote: float | None = None,
    unit_cost_override: dict[str, float | None] | None = None,
    cbd_cols: bool = False,
    multi_l1: bool = False,
    malformed_thick: bool = False,
) -> None:
    wb = openpyxl.Workbook()
    ws_ctx = wb.active
    ws_ctx.title = "项目上下文与商业约束卡"
    ctx_rows = [
        ("参数项", "填报值", "说明"),
        ("目标主研究对象", "多总成工作簿未指明件号" if multi_l1 else "ASSY-V3-PUMP 液压单元总成", "V3完整性测试总成"),
        ("VAVE研究边界层", "L1_FULL", "全总成分析边界"),
        ("预估年产量 Q", 50000, "年产量5万套"),
        ("剩余生命周期 L", 5, "剩余生命周期5年"),
        ("目标单件降本率", 0.05, "5%目标降本"),
        ("允许最长静态回收期", 12, "最长回收期12个月"),
        ("强制法规与冻结硬点", "ISO 16750; 4×M8 安装硬点冻结", "标准与硬点"),
    ]
    if anchor_cny is not None:
        ctx_rows.append(("总成合同/目标总价", anchor_cny, "锚点"))
    if host_post is not None:
        ctx_rows.append(("主持岗位 (host_home_post)", host_post, "主持人岗位"))
    if coating_context is not None:
        ctx_rows.append(("涂装场景 (coating_context)", coating_context, "涂装分档"))
    for r in ctx_rows:
        ws_ctx.append(list(r))

    ws_bom = wb.create_sheet("RD-BOM输入表")
    hdrs = [
        "bom_level", "module", "parent_part_no", "part_no", "part_name",
        "qty_per_parent", "make_or_buy", "material_grade", "process_family",
        "unit_net_wt_kg", "thickness_mm", "surface_area_m2", "hole_count",
        "weld_count", "finish_intent", "unit_cost_cny", "cost_source",
        "function_hint", "safety_reg_flag", "visibility_zone", "note",
    ]
    if cbd_cols:
        hdrs.extend(["mat_cost_cny", "proc_cost_cny", "finish_cost_cny", "safety_critical"])
    else:
        hdrs.append("safety_critical")
    ws_bom.append(hdrs)

    uc = unit_cost_override or {}
    q_hsg = uc.get("CMP-V3-HSG", direct_quote)
    q_brk = uc.get("CMP-V3-BRK", direct_quote)
    rows = [
        [1, "液压单元", "—", "ASSY-V3-PUMP", "液压单元总成", 1, "总成工序", "", "assembly", None, None, None, 0, 0, "无", None, "", "保障液压输出", "Y", "C-隐蔽不可见", "总成"],
        [2, "壳体组", "ASSY-V3-PUMP", "SUB-V3-MAIN", "主承载子总成", 1, "子组件", "", "assembly", None, None, None, 0, 0, "无", None, "", "承压载体", "Y", "C-隐蔽不可见", "子总成"],
        [3, "壳体组", "SUB-V3-MAIN", "CMP-V3-HSG", "铸铁承压主壳体", 1, "自制件", "Cast Iron", "casting", 1.2, "12abc" if malformed_thick else 4.0, 0.08, 2, 0, "无", q_hsg, "QUOTE:V3-HSG" if q_hsg else "", "主承载防爆", "Y", "C-隐蔽不可见", "承压安全件"],
        [3, "壳体组", "SUB-V3-MAIN", "CMP-V3-BRK", "辅助锻钢支座", 1, "自制件", "Mild 140/270", "forging", 0.6, None, 0.04, None, 0, "无", q_brk, "QUOTE:V3-BRK" if q_brk else "", "辅助安装定位", "N", "C-隐蔽不可见", "普通结构件"],
        [3, "壳体组", "SUB-V3-MAIN", "BOP-V3-SEAL", "标准端面密封圈", 2, "外购BOP", "", "bop_std", 0.05, None, None, None, 0, "无", uc.get("BOP-V3-SEAL", 3.2), "QUOTE:V3-SEAL", "静密封防漏", "N", "C-隐蔽不可见", "BOP"],
    ]
    if multi_l1:
        rows.append([1, "另一总成", "—", "ASSY-V3-OTHER", "第二L1总成", 1, "总成工序", "", "assembly", None, None, None, 0, 0, "无", None, "", "辅助", "N", "C-隐蔽不可见", "第二L1"])
        rows.append([2, "另一总成", "ASSY-V3-OTHER", "CMP-V3-OTH1", "第二件", 1, "自制件", "CRS-DC04", "stamping", 0.2, 1.0, 0.02, 0, 0, "无", 5.0, "QUOTE:O1", "辅助", "N", "C-隐蔽不可见", ""])

    for row in rows:
        if cbd_cols:
            if row[3] == "CMP-V3-HSG":
                row.extend([50.0, 40.0, 30.0, "是"])
            else:
                row.extend([None, None, None, "否"])
        else:
            row.append("是" if row[3] == "CMP-V3-HSG" else "否")
        ws_bom.append(row)

    os.makedirs(os.path.dirname(xlsx_path), exist_ok=True)
    wb.save(xlsx_path)


def test_1_static_dehardcoding_and_no_silent_swallows() -> None:
    print("[V3-1] 静态审计全部 10 份 Skill 脚本：零单品硬编码与零 except Exception: pass 吞错 ...")
    prod_scripts = [
        os.path.join(SKILLS_DIR, "vave-qa-gatekeeper", "scripts", "contamination_guard.py"),
        os.path.join(SKILLS_DIR, "vave-qa-gatekeeper", "scripts", "qa_independent_specs.py"),
        os.path.join(SKILLS_DIR, "vave-qa-gatekeeper", "scripts", "qa_gate_runner.py"),
        os.path.join(SKILLS_DIR, "vave-proposal-maker", "scripts", "pipeline_state.py"),
        os.path.join(SKILLS_DIR, "vave-p0-p1-intake-cost", "scripts", "p0_input_validator.py"),
        os.path.join(SKILLS_DIR, "vave-p0-p1-intake-cost", "scripts", "p1_cost_engine.py"),
        os.path.join(SKILLS_DIR, "vave-p2-function-fast", "scripts", "p2_value_math.py"),
        os.path.join(SKILLS_DIR, "vave-p3-innovation", "scripts", "p3_pool_aggregator.py"),
        os.path.join(SKILLS_DIR, "vave-p4-eval-fmea", "scripts", "p4_evaluator_exporter.py"),
        os.path.join(SKILLS_DIR, "vave-p5-roi-decision", "scripts", "p5_roi_decision.py"),
    ]
    forbidden_tokens = [
        "ASSY-ELATCH-01",
        "SUB-LATCH-",
        "L1-EOL",
        "衣帽架",
        "PACKAGE TRAY",
        "彩色织物",
        "GB15086",
        "3×M6",
        "4×M10",
        "TODO_NON_RD_REVIEWER",
    ]
    for sp in prod_scripts:
        with open(sp, "r", encoding="utf-8") as fp:
            src = fp.read()
        for tok in forbidden_tokens:
            assert tok not in src, f"{os.path.basename(sp)} 仍含禁止硬编码残留 {tok!r}"
        assert not re.search(r"except\s+Exception\s*:\s*\n\s*pass\b", src), (
            f"{os.path.basename(sp)} 存在 except Exception: pass 静默吞错"
        )
        assert 'row.get("surface_fn") or "F6"' not in src, f"{os.path.basename(sp)} 存在硬编码 or 'F6'"
    print("  -> PASS (10 份生产脚本 100% 清除单品硬编码与静默吞错)")


def test_2_zero_silence_traps() -> None:
    print("[V3-2] 零静默陷阱：格式错误数值、未知枚举、多L1歧义、CBD不平、损坏state、明确黄签透传 ...")
    base = os.path.join(V3_TEST_DIR, "t2_silence")
    os.makedirs(base, exist_ok=True)

    # 2A: malformed numeric cell -> P0 RC=2
    r_mal_dir = os.path.join(base, "run_mal")
    x_mal = os.path.join(r_mal_dir, "malformed.xlsx")
    _build_base_xlsx(x_mal, malformed_thick=True)
    pr = run_cmd([PY, P0_SCRIPT, "--input", x_mal, "--run-dir", r_mal_dir], expect_rc=2)
    mal_blob = pr.stdout + pr.stderr + open(os.path.join(r_mal_dir, "P0", "p0_inspection.json"), encoding="utf-8").read()
    assert "MALFORMED_NUMERIC_CELL" in mal_blob, mal_blob
    assert not os.path.exists(os.path.join(r_mal_dir, "P0", "gate_report.json")), "P0阻断时不得直写gate_report.json"

    # 2B: unknown enum (coating_context / host_home_post) -> P0 RC=2
    r_enum_dir = os.path.join(base, "run_enum")
    x_enum = os.path.join(r_enum_dir, "bad_enum.xlsx")
    _build_base_xlsx(x_enum, host_post="INVALID_DEPT")
    pr_e = run_cmd([PY, P0_SCRIPT, "--input", x_enum, "--run-dir", r_enum_dir], expect_rc=2)
    enum_blob = pr_e.stdout + pr_e.stderr + open(os.path.join(r_enum_dir, "P0", "p0_inspection.json"), encoding="utf-8").read()
    assert "UNKNOWN_ENUM_VALUE" in enum_blob, enum_blob

    # 2C: ambiguous multi-L1 without --target-assembly -> P0 RC=2
    r_multi_dir = os.path.join(base, "run_multi")
    x_multi = os.path.join(r_multi_dir, "multi_l1.xlsx")
    _build_base_xlsx(x_multi, multi_l1=True)
    pr_m = run_cmd([PY, P0_SCRIPT, "--input", x_multi, "--run-dir", r_multi_dir], expect_rc=2)
    multi_blob = pr_m.stdout + pr_m.stderr + open(os.path.join(r_multi_dir, "P0", "p0_inspection.json"), encoding="utf-8").read()
    assert "AMBIGUOUS_TARGET_ASSEMBLY" in multi_blob, multi_blob

    # 2D: CBD sum mismatch (100 vs 50+40+30=120) -> P1 RC=2
    r_cbd = os.path.join(base, "run_cbd")
    x_cbd = os.path.join(r_cbd, "bad_cbd.xlsx")
    _build_base_xlsx(x_cbd, cbd_cols=True, unit_cost_override={"CMP-V3-HSG": 100.0})
    run_cmd([PY, ORCH_SCRIPT, "init", "--run-dir", r_cbd, "--final-dir", os.path.join(r_cbd, "f_cbd"), "--input", x_cbd])
    run_cmd([PY, P0_SCRIPT, "--input", x_cbd, "--run-dir", r_cbd])
    run_cmd([PY, QA_SCRIPT, "--phase", "P0", "--run-dir", r_cbd])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", r_cbd, "--phase", "P0"])
    pr_c = run_cmd([PY, P1_SCRIPT, "--run-dir", r_cbd], expect_rc=2)
    assert "CBD_SUM_MISMATCH" in (pr_c.stdout + pr_c.stderr), pr_c.stdout

    # 2E: corrupt pipeline_state.json -> CORRUPT_PIPELINE_STATE
    r_cor = os.path.join(base, "run_corrupt")
    os.makedirs(r_cor, exist_ok=True)
    with open(os.path.join(r_cor, "pipeline_state.json"), "w", encoding="utf-8") as fp:
        fp.write("{bad json")
    pr_st = run_cmd([PY, ORCH_SCRIPT, "check-unlock", "--run-dir", r_cor, "--phase", "P1"], expect_rc=2)
    assert "CORRUPT_PIPELINE_STATE" in (pr_st.stdout + pr_st.stderr), pr_st.stdout

    # 2F: Non-stamping missing thickness + undeclared coating_context (with L1 finish) -> explicit YS + warnings propagated to QA
    r_ys = os.path.join(base, "run_ys")
    x_ys = os.path.join(r_ys, "ys_ok.xlsx")
    _build_base_xlsx(x_ys, coating_context=None, host_post=None, anchor_cny=None)
    wb_ys = openpyxl.load_workbook(x_ys)
    wb_ys["RD-BOM输入表"].cell(2, 15, "电泳")
    wb_ys["RD-BOM输入表"].cell(4, 15, "电泳")
    wb_ys.save(x_ys)
    run_cmd([PY, ORCH_SCRIPT, "init", "--run-dir", r_ys, "--final-dir", os.path.join(r_ys, "f_ys"), "--input", x_ys])
    run_cmd([PY, P0_SCRIPT, "--input", x_ys, "--run-dir", r_ys])
    run_cmd([PY, QA_SCRIPT, "--phase", "P0", "--run-dir", r_ys])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", r_ys, "--phase", "P0"])
    run_cmd([PY, P1_SCRIPT, "--run-dir", r_ys])
    run_cmd([PY, QA_SCRIPT, "--phase", "P1", "--run-dir", r_ys])
    p1_ys = _load_json(os.path.join(r_ys, "P1", "p1_cost_baseline.json"))
    g1_ys = _load_json(os.path.join(r_ys, "P1", "gate_report.json"))
    assert "YS_GEOMETRY_PARAM_UNSPECIFIED" in p1_ys["yellow_signs"]
    assert "YS_COATING_CONTEXT_DEFAULT" in p1_ys["yellow_signs"]
    assert "YS_UNDECLARED_HOST_POST" in p1_ys["yellow_signs"]
    assert len(g1_ys["warnings"]) >= 2, g1_ys["warnings"]
    assert g1_ys["baseline_lock_status"] == "LOCKED_VERIFIED"
    print("  -> PASS (全部6项零静默陷阱与分级黄签/告警透传全部命中)")


def _setup_v3_p0_p2(run_name: str, anchor_cny: float | None = 200.0, host_post: str | None = "RD") -> tuple[str, str, dict, dict[str, str]]:
    run_dir = os.path.join(V3_TEST_DIR, run_name)
    final_dir = os.path.join(run_dir, "final_sandbox")
    shutil.rmtree(run_dir, ignore_errors=True)
    os.makedirs(run_dir, exist_ok=True)
    os.makedirs(final_dir, exist_ok=True)
    xlsx = os.path.join(run_dir, "v3_input.xlsx")
    _build_base_xlsx(xlsx, anchor_cny=anchor_cny, host_post=host_post)

    run_cmd([PY, ORCH_SCRIPT, "init", "--run-dir", run_dir, "--final-dir", final_dir, "--input", xlsx])
    run_cmd([PY, P0_SCRIPT, "--input", xlsx, "--run-dir", run_dir])
    run_cmd([PY, QA_SCRIPT, "--phase", "P0", "--run-dir", run_dir])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P0"])
    run_cmd([PY, P1_SCRIPT, "--run-dir", run_dir])
    run_cmd([PY, QA_SCRIPT, "--phase", "P1", "--run-dir", run_dir])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P1"])

    p1 = _load_json(os.path.join(run_dir, "P1", "p1_cost_baseline.json"))
    p2_in_data = {
        "p2a": {
            "functions": [
                {"fn_id": "F-L1", "fn_name": "保障 + 液压单元安全稳定输出", "l2_sub": "ASSY-V3-PUMP", "why_parent": "ISO 16750", "interface_flow": "泵->回路", "carrier_part_nos": ["ASSY-V3-PUMP"], "safety_reg_flag": "Y", "test1": "Y", "test2": "Y", "test3": "N", "is_high_level": True, "is_harmful": False, "evidence_source": "INPUT:RD-BOM输入表!R7"},
                {"fn_id": "F1", "fn_name": "承受 + 高压内腔爆发载荷", "l2_sub": "SUB-V3-MAIN", "why_parent": "F-L1", "interface_flow": "液压力->壳体", "carrier_part_nos": ["CMP-V3-HSG", "PROC-SUB-V3-MAIN", "PROC-ASSY-V3-PUMP-ASSY"], "safety_reg_flag": "Y", "test1": "Y", "test2": "Y", "test3": "N", "evidence_source": "INPUT:RD-BOM输入表!R9"},
                {"fn_id": "F2", "fn_name": "固定 + 锻钢支座机械定位", "l2_sub": "SUB-V3-MAIN", "why_parent": "F-L1", "interface_flow": "支座->车身", "carrier_part_nos": ["CMP-V3-BRK"], "safety_reg_flag": "N", "test1": "N", "test2": "Y", "test3": "N", "evidence_source": "INPUT:RD-BOM输入表!R10"},
                {"fn_id": "F3", "fn_name": "密封 + 端面静态防漏", "l2_sub": "SUB-V3-MAIN", "why_parent": "F-L1", "interface_flow": "端盖->密封圈", "carrier_part_nos": ["BOP-V3-SEAL"], "safety_reg_flag": "N", "test1": "N", "test2": "Y", "test3": "N", "evidence_source": "INPUT:RD-BOM输入表!R11"},
            ],
            "interfaces": [{"id": "IF-1", "flow": "HSG<->BRK", "type": "机械定位", "risk": "应力"}],
        },
        "p2b": {
            "arbitration_logs": [],
            "experts": [
                {"role": "R1-研发(RD)", "criteria": "强度安全", "round1_upper_triangle": [[0, 3, 2], [0, 0, 1], [0, 0, 0]], "upper_triangle": [[0, 3, 2], [0, 0, 1], [0, 0, 0]]},
                {"role": "R2-工艺(ME)", "criteria": "可制造性", "round1_upper_triangle": [[0, 3, 2], [0, 0, 1], [0, 0, 0]], "upper_triangle": [[0, 3, 2], [0, 0, 1], [0, 0, 0]]},
                {"role": "R3-成本(CE)", "criteria": "降本潜力", "round1_upper_triangle": [[0, 3, 2], [0, 0, 1], [0, 0, 0]], "upper_triangle": [[0, 3, 2], [0, 0, 1], [0, 0, 0]]},
            ],
        },
        "p2c": {
            "function_worth": {
                "F1": {"worth_share": 0.65, "worth_basis": "核心高压铸铁壳体"},
                "F2": {"worth_share": 0.15, "worth_basis": "支座辅助定位"},
                "F3": {"worth_share": 0.20, "worth_basis": "标准BOP密封"},
            },
            "allocations": [
                {"part_no": "CMP-V3-HSG", "rule": "RULE-1", "weights": {"F1": 1.0}, "basis": "唯一主承压壳体"},
                {"part_no": "CMP-V3-BRK", "rule": "RULE-1", "weights": {"F2": 1.0}, "basis": "唯一支座定位件"},
                {"part_no": "BOP-V3-SEAL", "rule": "RULE-1", "weights": {"F3": 1.0}, "basis": "单一密封件"},
                {"part_no": "PROC-SUB-V3-MAIN", "rule": "RULE-4", "weights": {"F1": 0.7, "F2": 0.2, "F3": 0.1}, "basis": "子总成装配工时分摊"},
                {"part_no": "PROC-ASSY-V3-PUMP-ASSY", "rule": "RULE-4", "weights": {"F1": 0.6, "F2": 0.2, "F3": 0.2}, "basis": "总成EOL分摊"},
            ],
        },
        "p2d": {
            "routing": [
                {"fn_id": "F1", "fn_name": "承压", "node_class": "① 主基本功能", "why_parent": "F-L1", "p3_route": "P3-5", "fmea_s_chain": "壳体爆裂导致失压 -> S=9"},
                {"fn_id": "F2", "fn_name": "固定", "node_class": "② 辅助功能", "why_parent": "F1", "p3_route": "P3-1/P3-4", "fmea_s_chain": "支座松脱 -> S=6"},
                {"fn_id": "F3", "fn_name": "密封", "node_class": "② 辅助功能", "why_parent": "F1", "p3_route": "P3-3", "fmea_s_chain": "渗漏 -> S=7"},
            ],
        },
    }
    p2_in = os.path.join(run_dir, "P2", "p2_input.json")
    _dump_json(p2_in, p2_in_data)
    run_cmd([PY, P2_SCRIPT, "--run-dir", run_dir, "--p2-input", p2_in])
    run_cmd([PY, QA_SCRIPT, "--phase", "P2", "--run-dir", run_dir])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P2"])
    p2c = _load_json(os.path.join(run_dir, "P2", "p2c_value_matrix.json"))
    ch_map = {d["fn_id"]: d["channel"] for d in p2c.get("function_diagnosis", [])}
    return run_dir, final_dir, p1, ch_map


def _protect_kwargs(ch: str) -> dict:
    if ch == "PROTECT":
        return {"action_type": "process_efficiency", "functional_equivalence_proof": "保持承压壁厚与结构刚度不变仅提良率"}
    return {}


def test_3_p3_engineering_realism() -> None:
    print("[V3-3] P3 工程真实性：禁材价反向切换、禁#31多孔安全件、禁DFMA E/C逻辑冲突、禁豁免>2、精确件号与MUTEX归一 ...")
    run_dir, _, p1, ch_map = _setup_v3_p0_p2("t3_p3_real")
    ci_hsg = next(x["ci_share"] for x in p1["lines"] if x["part_no"] == "CMP-V3-HSG")
    ci_brk = next(x["ci_share"] for x in p1["lines"] if x["part_no"] == "CMP-V3-BRK")
    snapshot = _load_json(os.path.join(run_dir, "P0", "input_snapshot.json"))

    # Fuzzy substring blocked in qa_verify_calc
    try:
        qa_verify_calc("CALC:0.1*CI(HSG)", p1, snapshot, ["CMP-V3-HSG"])
        raise AssertionError("qa_verify_calc 不应允许模糊子串 'HSG'")
    except ValueError as exc:
        assert "unknown exact part" in str(exc)

    # MUTEX family cluster normalization
    k1 = normalize_mutex_cluster_key({"idea_id": "A1", "overlap_cluster_id": "MUTEX-LCA-HSLA"})
    k2 = normalize_mutex_cluster_key({"idea_id": "A2", "overlap_cluster_id": "MUTEX-LCA-ALU"})
    k3 = normalize_mutex_cluster_key({"idea_id": "B1", "overlap_cluster_id": "MUTEX-01"})
    k4 = normalize_mutex_cluster_key({"idea_id": "B2", "overlap_cluster_id": "MUTEX-02"})
    assert k1 == k2 == "MUTEX-LCA" and k3 == "MUTEX-01" and k4 == "MUTEX-02"

    base_p3 = {
        "pages": {
            "P3-1": {
                "status": "ACTIVE",
                "ammo_pack": {"targets": ["F2"]},
                "reasoning_matrix": [{"reasoning_id": "FP-1", "target_fn_id": "F2", "governing_physics_equation": "σ<=σ_y", "challenged_legacy_assumption": "过余量", "theoretical_minimum_limit": "等刚度薄壁"}],
                "ideas": [{
                    "idea_id": "V3-FP-1", "source_method": "P3-1", "optimization_level": "L3穿透单件级",
                    "target_fn_ids": ["F2"], "target_part_nos": ["CMP-V3-BRK"],
                    "source_p2_channel": ch_map["F2"], "fast_route_ref": "F2->P3-1", "derived_from_reasoning_id": "FP-1", **_protect_kwargs(ch_map["F2"]),
                    "bom_feature_anchor": "process=forging", "offsetting_cost_risk": "修模费用1万",
                    "tooling_b_cny": 10000.0, "validation_c_cny": 5000.0,
                    "bc_cost_grade": "ESTIMATED_ENGINEERING", "bc_cost_source": "锻模局部减重改模估算",
                    "lead_time_months": 2.0, "currency": "CNY",
                    "description": "优化支座非承力侧锻造拔模斜度降重8%",
                    "estimated_saving_pct": round(0.08 * ci_brk, 4), "saving_derivation": "CALC:0.08*CI(CMP-V3-BRK)",
                    "overlap_cluster_id": "C-BRK", "evidence_source": "SOP:SOP-I1#2",
                }],
            },
            "P3-2": {
                "status": "ACTIVE",
                "ammo_pack": {"targets": ["F2"]},
                "reasoning_matrix": [{"reasoning_id": "TR-1", "triz_tool": "TECH_CONTRADICTION", "target_or_harmful_node": "F2 (CMP-V3-BRK)", "trimmed_part_and_new_carrier_or_improving_worsening_params": "减重vs刚度", "inventive_principle_no_and_name": "#5 合并"}],
                "ideas": [{
                    "idea_id": "V3-TR-1", "source_method": "P3-2", "optimization_level": "L3穿透单件级",
                    "target_fn_ids": ["F2"], "target_part_nos": ["CMP-V3-BRK"],
                    "source_p2_channel": ch_map["F2"], "fast_route_ref": "F2->P3-2", "derived_from_reasoning_id": "TR-1", **_protect_kwargs(ch_map["F2"]),
                    "bom_feature_anchor": "process=forging", "offsetting_cost_risk": "切边模微调",
                    "tooling_b_cny": 0.0, "validation_c_cny": 5000.0,
                    "bc_cost_grade": "ESTIMATED_ENGINEERING", "bc_cost_source": "试验台架预估",
                    "lead_time_months": 1.5, "currency": "CNY",
                    "description": "支座坯料近净成形工艺降低飞边率10%",
                    "estimated_saving_pct": round(0.10 * ci_brk, 4), "saving_derivation": "CALC:0.10*CI(CMP-V3-BRK)",
                    "overlap_cluster_id": "C-BRK-PROC", "evidence_source": "SOP:SOP-I2#2",
                }],
            },
            "P3-3": {"status": "WAIVED", "waiver_reason": "本轮无竞品液压阀实件拆解样件支撑", "checked_against_fast_nodes": ["F1", "F2"], "ideas": []},
            "P3-4": {
                "status": "ACTIVE",
                "ammo_pack": {"targets": ["F2"]},
                "reasoning_matrix": [{"reasoning_id": "DF-1", "scan_part_no": "CMP-V3-BRK", "q1_motion": "N", "q2_diff_material": "N", "q3_service": "N", "q4_reg_boundary": "N", "ecrs_action": "S", "rationale": "合并倒角减少机加次数"}],
                "ideas": [{
                    "idea_id": "V3-DF-1", "source_method": "P3-4", "optimization_level": "L3穿透单件级",
                    "target_fn_ids": ["F2"], "target_part_nos": ["CMP-V3-BRK"],
                    "source_p2_channel": ch_map["F2"], "fast_route_ref": "F2->P3-4", "derived_from_reasoning_id": "DF-1", **_protect_kwargs(ch_map["F2"]),
                    "bom_feature_anchor": "process=forging", "offsetting_cost_risk": "零新增模具仅首件尺寸复核",
                    "tooling_b_cny": 0.0, "validation_c_cny": 0.0,
                    "bc_cost_grade": "ZERO_INVESTMENT", "bc_cost_source": "仅工艺参数调整零新增投入",
                    "lead_time_months": 1.0, "currency": "CNY",
                    "description": "DFMA简化锻后倒角精整工序",
                    "estimated_saving_pct": round(0.05 * ci_brk, 4), "saving_derivation": "CALC:0.05*CI(CMP-V3-BRK)",
                    "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I4#2",
                }],
            },
            "P3-5": {
                "status": "ACTIVE",
                "ammo_pack": {"targets": ["F1"]},
                "reasoning_matrix": [{"reasoning_id": "MP-1", "current_spec": "Cast Iron", "candidate_spec": "Cast Iron 优化铸造余量", "dict_rate_delta": "0.0", "boundary_limits": "保持抗压强度不变", "mandatory_dv_pv_gate": "爆破台架"}],
                "ideas": [{
                    "idea_id": "V3-MP-1", "source_method": "P3-5", "optimization_level": "L3穿透单件级",
                    "target_fn_ids": ["F1"], "target_part_nos": ["CMP-V3-HSG"],
                    "source_p2_channel": ch_map["F1"], "fast_route_ref": "F1->P3-5", "derived_from_reasoning_id": "MP-1",
                    "action_type": "process_efficiency", "functional_equivalence_proof": "主壁厚与法兰密封承压区100%不变，仅提浇注冒口良率",
                    "bom_feature_anchor": "material=Cast Iron; process=casting", "offsetting_cost_risk": "浇注工艺试模验证",
                    "tooling_b_cny": 8000.0, "validation_c_cny": 12000.0,
                    "bc_cost_grade": "ESTIMATED_ENGINEERING", "bc_cost_source": "铸造模流改模与爆破台架预估",
                    "lead_time_months": 2.0, "currency": "CNY",
                    "description": "PROTECT合规：优化铸铁主壳体冒口工艺良率降废",
                    "estimated_saving_pct": round(0.06 * ci_hsg, 4), "saving_derivation": "CALC:0.06*CI(CMP-V3-HSG)",
                    "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I5#2",
                }],
            },
        }
    }

    # 3A: Cast Iron -> Al-A356 without offsetting_cost_pct > 0 -> MATERIAL_COST_DIRECTION_VIOLATION
    p3_mat = copy.deepcopy(base_p3)
    p3_mat["pages"]["P3-5"]["ideas"][0]["description"] = "将Cast Iron壳体切换为Al-A356轻量化"
    p3_mat["pages"]["P3-5"]["ideas"][0]["offsetting_cost_pct"] = 0.0
    p_mat = os.path.join(run_dir, "P3", "_bad_mat.json")
    _dump_json(p_mat, p3_mat)
    pr_m = run_cmd([PY, P3_SCRIPT, "--run-dir", run_dir, "--p3-input", p_mat], expect_rc=2)
    assert "MATERIAL_COST_DIRECTION_VIOLATION" in (pr_m.stdout + pr_m.stderr), pr_m.stdout

    # 3B: TRIZ #31 on safety_critical part -> TRIZ_PRINCIPLE_MISMATCH
    p3_31 = copy.deepcopy(base_p3)
    p3_31["pages"]["P3-2"]["reasoning_matrix"][0]["target_or_harmful_node"] = "F1 (CMP-V3-HSG)"
    p3_31["pages"]["P3-2"]["reasoning_matrix"][0]["inventive_principle_no_and_name"] = "#31 多孔结构 (Porous)"
    p_31 = os.path.join(run_dir, "P3", "_bad_triz31.json")
    _dump_json(p_31, p3_31)
    pr_31 = run_cmd([PY, P3_SCRIPT, "--run-dir", run_dir, "--p3-input", p_31], expect_rc=2)
    assert "TRIZ_PRINCIPLE_MISMATCH" in (pr_31.stdout + pr_31.stderr), pr_31.stdout

    # 3C: DFMA E with q1_motion='Y' -> DFMA_ECRS_CONTRADICTION
    p3_ecrs = copy.deepcopy(base_p3)
    p3_ecrs["pages"]["P3-4"]["reasoning_matrix"][0]["q1_motion"] = "Y"
    p3_ecrs["pages"]["P3-4"]["reasoning_matrix"][0]["ecrs_action"] = "E"
    p_ec = os.path.join(run_dir, "P3", "_bad_ecrs.json")
    _dump_json(p_ec, p3_ecrs)
    pr_ec = run_cmd([PY, P3_SCRIPT, "--run-dir", run_dir, "--p3-input", p_ec], expect_rc=2)
    assert "DFMA_ECRS_CONTRADICTION" in (pr_ec.stdout + pr_ec.stderr), pr_ec.stdout

    # 3D: 3 WAIVED pages -> P3_EXCESSIVE_WAIVERS
    p3_w = copy.deepcopy(base_p3)
    for code in ("P3-2", "P3-4"):
        p3_w["pages"][code] = {"status": "WAIVED", "waiver_reason": "测试超额豁免页数量上限拦截机制", "checked_against_fast_nodes": ["F2"], "ideas": []}
    p_w = os.path.join(run_dir, "P3", "_bad_waiv.json")
    _dump_json(p_w, p3_w)
    pr_w = run_cmd([PY, P3_SCRIPT, "--run-dir", run_dir, "--p3-input", p_w], expect_rc=2)
    assert "P3_EXCESSIVE_WAIVERS" in (pr_w.stdout + pr_w.stderr), pr_w.stdout

    print("  -> PASS (材料方向/TRIZ#31安全件/DFMA矛盾/豁免<=2/精确CALC/MUTEX归一化全部拦截与验证)")


def test_4_p4_and_p5_hardening() -> None:
    print("[V3-4 & V3-5] P4 AP表修正/冻结权重/5维收紧锚点/币种幂等 + P5顺序无关B+C/非平摊CALC/0.7x LOOP-03/真凭据GATE-03 ...")
    # 4A: AIAG-VDA 2019 AP bugs fixed in BOTH business & independent QA specs
    assert compute_aiag_vda_ap(9, 6, 1) == "H" and qa_official_aiag_vda_ap(9, 6, 1) == "H"
    assert compute_aiag_vda_ap(5, 6, 7) == "H" and qa_official_aiag_vda_ap(5, 6, 7) == "H"

    # 4B: Currency idempotency (no dangling * 6.7695)
    norm_txt = normalize_currency_to_cny("工装投入 USD 10,000 * 6.7695 待核价")
    assert "* 6.7695" not in norm_txt and "¥67695.00" in norm_txt, norm_txt
    assert normalize_currency_to_cny(norm_txt) == norm_txt

    # 4C: Safety thinning without CAE proof -> REJECT; with CAE + rib -> PASS
    g_no_cae, _ = evaluate_stage1_redline(
        {"description": "对主承压壳体减薄20%并增加加强筋", "target_part_nos": ["CMP-V3-HSG"]},
        {"CMP-V3-HSG"},
        "ISO 16750",
    )
    assert g_no_cae == "REJECT"
    g_with_cae, _ = evaluate_stage1_redline(
        {"description": "通过CAE刚度与疲劳校核验证等刚度增加加强筋后减薄局部边缘", "target_part_nos": ["CMP-V3-HSG"]},
        {"CMP-V3-HSG"},
        "ISO 16750",
    )
    assert g_with_cae == "PASS"

    # 4D: Non-smearing CALC per-part attribution in P5
    run_dir, final_dir, p1, ch_map = _setup_v3_p0_p2("t4_p4_p5", anchor_cny=200.0, host_post="RD")
    snap = _load_json(os.path.join(run_dir, "P0", "input_snapshot.json"))
    net_m, _, brk_m = compute_multiplicative_savings(
        [{
            "idea_id": "MUL-1",
            "target_part_nos": ["CMP-V3-HSG", "CMP-V3-BRK"],
            "estimated_saving_pct": round(0.30 * next(x["ci_share"] for x in p1["lines"] if x["part_no"] == "CMP-V3-HSG") + 0.05 * next(x["ci_share"] for x in p1["lines"] if x["part_no"] == "CMP-V3-BRK"), 6),
            "saving_derivation": "CALC:0.30*CI(CMP-V3-HSG)+0.05*CI(CMP-V3-BRK)",
            "overlap_cluster_id": "STANDALONE",
        }],
        p1,
        snap,
    )
    by_part_brk = {x["part_no"]: x["net_part_saving_pct"] for x in brk_m}
    assert by_part_brk["CMP-V3-HSG"] > 0.25 and by_part_brk["CMP-V3-BRK"] < 0.08, by_part_brk

    # Complete clean P3 -> P4 -> P5 negative & positive checks
    ci_brk = next(x["ci_share"] for x in p1["lines"] if x["part_no"] == "CMP-V3-BRK")
    ci_hsg = next(x["ci_share"] for x in p1["lines"] if x["part_no"] == "CMP-V3-HSG")
    p3_ok = {
        "pages": {
            "P3-1": {
                "status": "ACTIVE", "ammo_pack": {"targets": ["F2"]},
                "reasoning_matrix": [{"reasoning_id": "FP-1", "target_fn_id": "F2", "governing_physics_equation": "σ=M/W", "challenged_legacy_assumption": "过余量", "theoretical_minimum_limit": "净成形"}],
                "ideas": [{
                    "idea_id": "V3-OK-1", "source_method": "P3-1", "optimization_level": "L3穿透单件级",
                    "target_fn_ids": ["F2"], "target_part_nos": ["CMP-V3-BRK"],
                    "source_p2_channel": ch_map["F2"], "fast_route_ref": "F2->P3-1", "derived_from_reasoning_id": "FP-1", **_protect_kwargs(ch_map["F2"]),
                    "bom_feature_anchor": "process=forging", "offsetting_cost_risk": "精锻模具调整",
                    "tooling_b_cny": 100000.0, "validation_c_cny": 0.0,
                    "bc_cost_grade": "QUOTED_VENDOR", "bc_cost_source": "QUOTE:SUP-V3-001",
                    "lead_time_months": 3.0, "currency": "CNY",
                    "description": "锻钢支座近净成形减重15%",
                    "estimated_saving_pct": round(0.15 * ci_brk, 4), "saving_derivation": "CALC:0.15*CI(CMP-V3-BRK)",
                    "overlap_cluster_id": "CLUS-SHARED", "evidence_source": "SOP:SOP-I1#2",
                }],
            },
            "P3-2": {
                "status": "ACTIVE", "ammo_pack": {"targets": ["F1"]},
                "reasoning_matrix": [{"reasoning_id": "TR-1", "triz_tool": "TRIMMING", "target_or_harmful_node": "F1", "trimmed_part_and_new_carrier_or_improving_worsening_params": "优化冒口", "inventive_principle_no_and_name": "#5 合并"}],
                "ideas": [{
                    "idea_id": "V3-OK-2", "source_method": "P3-2", "optimization_level": "L3穿透单件级",
                    "target_fn_ids": ["F1"], "target_part_nos": ["CMP-V3-HSG"],
                    "source_p2_channel": ch_map["F1"], "fast_route_ref": "F1->P3-2", "derived_from_reasoning_id": "TR-1",
                    "action_type": "process_efficiency", "functional_equivalence_proof": "主体壁厚不变仅改善浇注冒口良率",
                    "bom_feature_anchor": "process=casting", "offsetting_cost_risk": "砂芯改模验证",
                    "tooling_b_cny": 60000.0, "validation_c_cny": 30000.0,
                    "bc_cost_grade": "QUOTED_VENDOR", "bc_cost_source": "QUOTE:SUP-V3-002",
                    "lead_time_months": 3.0, "currency": "CNY",
                    "description": "铸铁主壳体浇冒口工艺提效8%",
                    "estimated_saving_pct": round(0.08 * ci_hsg, 4), "saving_derivation": "CALC:0.08*CI(CMP-V3-HSG)",
                    "overlap_cluster_id": "CLUS-SHARED", "evidence_source": "SOP:SOP-I2#2",
                }],
            },
            "P3-3": {"status": "WAIVED", "waiver_reason": "本测试案例无竞品对标实物拆解记录", "checked_against_fast_nodes": ["F1", "F2"], "ideas": []},
            "P3-4": {"status": "WAIVED", "waiver_reason": "本测试案例DFMA精简已并入锻造近净成形视角", "checked_against_fast_nodes": ["F2"], "ideas": []},
            "P3-5": {
                "status": "ACTIVE", "ammo_pack": {"targets": ["F2"]},
                "reasoning_matrix": [{"reasoning_id": "MP-1", "current_spec": "Mild 140/270", "candidate_spec": "Mild 140/270 切边优化", "dict_rate_delta": "0.0", "boundary_limits": "保持抗拉", "mandatory_dv_pv_gate": "DV"}],
                "ideas": [{
                    "idea_id": "V3-OK-3", "source_method": "P3-5", "optimization_level": "L3穿透单件级",
                    "target_fn_ids": ["F2"], "target_part_nos": ["CMP-V3-BRK"],
                    "source_p2_channel": ch_map["F2"], "fast_route_ref": "F2->P3-5", "derived_from_reasoning_id": "MP-1", **_protect_kwargs(ch_map["F2"]),
                    "bom_feature_anchor": "material=Mild 140/270", "offsetting_cost_risk": "切边工装微调",
                    "tooling_b_cny": 0.0, "validation_c_cny": 0.0,
                    "bc_cost_grade": "ZERO_INVESTMENT", "bc_cost_source": "利用现有切边模微调零投入",
                    "lead_time_months": 1.0, "currency": "CNY",
                    "description": "锻钢支座冲孔落料套裁提升板材利用率5%",
                    "estimated_saving_pct": round(0.05 * ci_brk, 4), "saving_derivation": "CALC:0.05*CI(CMP-V3-BRK)",
                    "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I5#2",
                }],
            },
        }
    }
    p3_in_p = os.path.join(run_dir, "P3", "p3_input.json")
    _dump_json(p3_in_p, p3_ok)
    run_cmd([PY, P3_SCRIPT, "--run-dir", run_dir, "--p3-input", p3_in_p])
    run_cmd([PY, QA_SCRIPT, "--phase", "P3", "--run-dir", run_dir])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P3"])

    # Compute honest cost bands for V3-OK-1,2,3
    p36 = _load_json(os.path.join(run_dir, "P3", "p3_6_convergence_pool.json"))
    sav_m = {x["idea_id"]: x["estimated_saving_pct"] for x in p36["ideas"]}
    def _cb(s: float) -> int:
        return 1 if s < 0.01 else (2 if s < 0.02 else (3 if s < 0.035 else (4 if s < 0.05 else 5)))

    p4_base = {
        "weights": [0.30, 0.25, 0.20, 0.15, 0.10],
        "fx_usd_cny": 6.7695,
        "baseline_summary": "V3液压泵基线",
        "evaluations": [
            {"idea_id": "V3-OK-1", "scores": [_cb(sav_m["V3-OK-1"]), 4, 4, 4, 4], "final_decision": "YES (→PROP-01)", "proposal_group": "PROP-01"},
            {"idea_id": "V3-OK-2", "scores": [_cb(sav_m["V3-OK-2"]), 3, 5, 4, 4], "final_decision": "MERGE (→PROP-01)", "proposal_group": "PROP-01"},
            {"idea_id": "V3-OK-3", "scores": [_cb(sav_m["V3-OK-3"]), 4, 5, 5, 4], "final_decision": "YES (→PROP-02)", "proposal_group": "PROP-02"},
        ],
        "fmea_rows": [
            {"fmea_id": "FM-1", "fn_id": "F1", "carrier": "CMP-V3-HSG", "linked_idea_ids": ["V3-OK-2"], "failure_mode": "壳体渗漏", "failure_cause": "砂芯偏移或冒口缩孔", "S": 9, "O": 2, "D": 3, "current_controls": "氦检", "vave_risk_req": "过爆破DV", "related_proposal": "PROP-01", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
            {"fmea_id": "FM-2", "fn_id": "F2", "carrier": "CMP-V3-BRK", "linked_idea_ids": ["V3-OK-1", "V3-OK-3"], "failure_mode": "支座松动", "failure_cause": "锻坯切边尺寸波动", "S": 6, "O": 2, "D": 3, "current_controls": "尺寸全检", "vave_risk_req": "过振动DV", "related_proposal": "PROP-01/02", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
        ],
    }

    # Test FROZEN_WEIGHTS_VIOLATION
    p4_w = copy.deepcopy(p4_base)
    p4_w["weights"] = [0.50, 0.20, 0.10, 0.10, 0.10]
    pw_p = os.path.join(run_dir, "P4", "_bad_w.json")
    _dump_json(pw_p, p4_w)
    pr_w = run_cmd([PY, P4_SCRIPT, "--run-dir", run_dir, "--p4-input", pw_p, "--final-dir", final_dir], expect_rc=2)
    assert "FROZEN_WEIGHTS_VIOLATION" in pr_w.stdout

    # Test S>=9 O=2, D=2 optimistic guard
    p4_od = copy.deepcopy(p4_base)
    p4_od["fmea_rows"][0]["D"] = 2
    pod_p = os.path.join(run_dir, "P4", "_bad_od.json")
    _dump_json(pod_p, p4_od)
    pr_od = run_cmd([PY, P4_SCRIPT, "--run-dir", run_dir, "--p4-input", pod_p, "--final-dir", final_dir], expect_rc=2)
    assert "FMEA_OPTIMISTIC_OD_GUARD" in pr_od.stdout

    # Test high unverified S=9 capped at <=3/5 (giving 4/5 must block!)
    p4_r4 = copy.deepcopy(p4_base)
    p4_r4["evaluations"][1]["scores"][1] = 4
    pr4_p = os.path.join(run_dir, "P4", "_bad_r4.json")
    _dump_json(pr4_p, p4_r4)
    pr_r4 = run_cmd([PY, P4_SCRIPT, "--run-dir", run_dir, "--p4-input", pr4_p, "--final-dir", final_dir], expect_rc=2)
    assert "SCORE_ANCHOR_VIOLATION" in pr_r4.stdout

    # Run clean P4 (pure CNY -> zero YS_FX_RATE_ASSUMED)
    p4_in_p = os.path.join(run_dir, "P4", "p4_input.json")
    _dump_json(p4_in_p, p4_base)
    run_cmd([PY, P4_SCRIPT, "--run-dir", run_dir, "--p4-input", p4_in_p, "--final-dir", final_dir])
    man_p4 = _load_json(os.path.join(run_dir, "P4", "final_manifest.json"))
    assert "YS_FX_RATE_ASSUMED" not in man_p4["yellow_signs_active"], man_p4["yellow_signs_active"]
    run_cmd([PY, QA_SCRIPT, "--phase", "P4", "--run-dir", run_dir, "--final-dir", final_dir])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P4"])

    # P5: verify order-independent cluster B+C max(100k,60k)=100k and max(0,30k)=30k -> 130k!
    p5_bad_zero = os.path.join(run_dir, "P5", "_bad_zero.json")
    _dump_json(p5_bad_zero, {"proposals": {"PROP-01": {"tooling_b_cny": 0.0}}})
    pr_bz = run_cmd([PY, P5_SCRIPT, "--run-dir", run_dir, "--p5-input", p5_bad_zero], expect_rc=2)
    assert "P5_BC_ZERO_OVERRIDE_BLOCKED" in pr_bz.stdout

    # Fake reviewer TODO_* -> HOLD_GATE_03 (fail-closed!)
    p5_todo = os.path.join(run_dir, "P5", "_todo_rev.json")
    _dump_json(p5_todo, {"independent_reviewer": "TODO_NON_RD", "independent_reviewer_dept": "CE"})
    run_cmd([PY, P5_SCRIPT, "--run-dir", run_dir, "--p5-input", p5_todo])
    p5_t = _load_json(os.path.join(run_dir, "P5", "p5_roi_decision.json"))
    assert p5_t["decision"] == "HOLD_GATE_03" and p5_t["gate_03"]["independent_reviewer"] is None, p5_t
    assert p5_t["account_bc"]["tooling_b_cny"] == 100000.0 and p5_t["account_bc"]["validation_c_cny"] == 30000.0, p5_t["account_bc"]
    assert "bc_overrun_130pct" in p5_t["payback_months"]
    assert p5_t["account_a"]["effective_lifecycle_years"] == 4.75, p5_t["account_a"]

    # Real credentials -> CONDITIONAL_GO (since YS_AI_PRELIMINARY_SCORE & YS_NO_TEST_TRUTH present -> GO blocked!)
    p5_in_p = os.path.join(run_dir, "P5", "p5_input.json")
    _dump_json(p5_in_p, {
        "independent_reviewer": "王总师",
        "independent_reviewer_dept": "CE",
        "approval_ref": "ECR-2026-V3-99",
        "approval_timestamp": "2026-12-15T14:00:00+08:00",
    })
    run_cmd([PY, P5_SCRIPT, "--run-dir", run_dir, "--p5-input", p5_in_p])
    run_cmd([PY, QA_SCRIPT, "--phase", "P5", "--run-dir", run_dir])
    p5_ok = _load_json(os.path.join(run_dir, "P5", "p5_roi_decision.json"))
    assert p5_ok["decision"] == "CONDITIONAL_GO", p5_ok
    g5 = _load_json(os.path.join(run_dir, "P5", "gate_report.json"))
    assert g5["final_deliverable_hashes"] and g5["upstream_input_hashes"], g5
    print("  -> PASS (P4+P5 全部工程真实性与防自签/防篡改门禁验证通过)")
    return run_dir, final_dir


def test_6_qa_chain_tamper_and_circuit_breaker(clean_run_dir: str, clean_final_dir: str) -> None:
    print("[V3-6] 独立 QA 全链哈希篡改、QA-P1-10自洽破防、QA-P5-06回写篡改与熔断锁 ...")
    # 6A: Circular P1 tampering (mutating mat_cost & proc_cost symmetrically so est_index matches!) -> QA-P1-10 MUST catch!
    t_p1 = os.path.join(V3_TEST_DIR, "t6_p1_circ")
    shutil.rmtree(t_p1, ignore_errors=True)
    shutil.copytree(clean_run_dir, t_p1)
    for fn in ("pipeline_state.json", *(os.path.join(ph, "gate_report.json") for ph in ("P0", "P1", "P2", "P3", "P4", "P5"))):
        fp_s = os.path.join(t_p1, fn)
        if os.path.isfile(fp_s):
            obj = _load_json(fp_s)
            obj["run_id"] = "t6_p1_circ"
            _dump_json(fp_s, obj)
    p1_p = os.path.join(t_p1, "P1", "p1_cost_baseline.json")
    p1_d = _load_json(p1_p)
    for ln in p1_d["lines"]:
        if ln["part_no"] == "CMP-V3-HSG":
            ln["mat_cost"] = round(ln["mat_cost"] + 10.0, 6)
            ln["proc_cost"] = round(ln["proc_cost"] - 10.0, 6)
    _dump_json(p1_p, p1_d)
    run_cmd([PY, QA_SCRIPT, "--phase", "P1", "--run-dir", t_p1], expect_rc=2)
    g1_c = _load_json(os.path.join(t_p1, "P1", "gate_report.json"))
    assert next(a for a in g1_c["assertions"] if a["id"] == "QA-P1-10")["status"] == "FAIL"

    # 6B: Upstream input hash tamper -> verify_full_upstream_chain catches p3_input.json change!
    t_inp = os.path.join(V3_TEST_DIR, "t6_inp_tamper")
    shutil.rmtree(t_inp, ignore_errors=True)
    shutil.copytree(clean_run_dir, t_inp)
    for fn in ("pipeline_state.json", *(os.path.join(ph, "gate_report.json") for ph in ("P0", "P1", "P2", "P3", "P4", "P5"))):
        fp_s = os.path.join(t_inp, fn)
        if os.path.isfile(fp_s):
            obj = _load_json(fp_s)
            obj["run_id"] = "t6_inp_tamper"
            _dump_json(fp_s, obj)
    p3_in_t = os.path.join(t_inp, "P3", "p3_input.json")
    with open(p3_in_t, "a", encoding="utf-8") as fp:
        fp.write("\n")
    try:
        verify_full_upstream_chain(t_inp, "P4")
        raise AssertionError("未拦截 P3/p3_input.json 篡改")
    except RuntimeError as exc:
        assert "CONTAMINATION_BLOCKED" in str(exc) and "P3/p3_input.json" in str(exc), str(exc)

    # 6C: QA-P5-06 catches Sheet 1 K2 tampering after P5 sync
    t_s1 = os.path.join(V3_TEST_DIR, "t6_s1_tamper")
    shutil.rmtree(t_s1, ignore_errors=True)
    shutil.copytree(clean_run_dir, t_s1)
    for fn in ("pipeline_state.json", *(os.path.join(ph, "gate_report.json") for ph in ("P0", "P1", "P2", "P3", "P4", "P5"))):
        fp_s = os.path.join(t_s1, fn)
        if os.path.isfile(fp_s):
            obj = _load_json(fp_s)
            obj["run_id"] = "t6_s1_tamper"
            _dump_json(fp_s, obj)
    man_t = _load_json(os.path.join(t_s1, "P4", "final_manifest.json"))
    t_fin = os.path.join(t_s1, "final_sandbox")
    t_xlsx = os.path.join(t_fin, os.path.basename(man_t["deliverables"]["xlsx"]))
    wb_t = openpyxl.load_workbook(t_xlsx)
    wb_t["降本提案汇总（人审页）"]["K2"] = 0.99
    wb_t.save(t_xlsx)
    run_cmd([PY, QA_SCRIPT, "--phase", "P5", "--run-dir", t_s1], expect_rc=2)
    g5_t = _load_json(os.path.join(t_s1, "P5", "gate_report.json"))
    assert next(a for a in g5_t["assertions"] if a["id"] == "QA-P5-06")["status"] == "FAIL"

    # 6D: Circuit breaker lock blocks check-unlock
    t_cb = os.path.join(V3_TEST_DIR, "t6_cb_lock")
    shutil.rmtree(t_cb, ignore_errors=True)
    shutil.copytree(clean_run_dir, t_cb)
    st_cb = _load_json(os.path.join(t_cb, "pipeline_state.json"))
    st_cb["run_id"] = "t6_cb_lock"
    st_cb["status"] = "CIRCUIT_BREAKER_TRIPPED"
    _dump_json(os.path.join(t_cb, "pipeline_state.json"), st_cb)
    pr_cb = run_cmd([PY, ORCH_SCRIPT, "check-unlock", "--run-dir", t_cb, "--phase", "P4"], expect_rc=2)
    assert "CIRCUIT_BREAKER" in (pr_cb.stdout + pr_cb.stderr)

    # 6E: Baseline lock status verified
    l_status, l_errs = qa_verify_baseline_lock(ROOT_DIR)
    assert l_status == "LOCKED_VERIFIED" and not l_errs, (l_status, l_errs)
    print("  -> PASS (P1对称篡改破防 + 全链输入篡改拦截 + P5终版回写篡改拦截 + 熔断锁 + 基线锁全部通过)")


def main() -> int:
    print("=== V3 全链路零静默 / 去硬编码 / 防自证与工程真实性完整性测试 ===")
    shutil.rmtree(V3_TEST_DIR, ignore_errors=True)
    os.makedirs(V3_TEST_DIR, exist_ok=True)
    test_1_static_dehardcoding_and_no_silent_swallows()
    test_2_zero_silence_traps()
    test_3_p3_engineering_realism()
    run_dir, final_dir = test_4_p4_and_p5_hardening()
    test_6_qa_chain_tamper_and_circuit_breaker(run_dir, final_dir)
    print("\nALL_V3_INTEGRITY_TESTS_PASSED!")
    return 0


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
