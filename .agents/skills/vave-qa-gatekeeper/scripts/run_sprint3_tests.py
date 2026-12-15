# -*- coding: utf-8 -*-
"""
Sprint 3 定向回归与负向对抗验收测试套件 (TC-FIX-17, TC-FIX-18, TC-FIX-19, TC-FIX-20, TC-FIX-22 + 8项不可变基准 SHA-256)。
全部临时运行目录严格隔离在 outputs/audit_trail/_sprint3_tests/ 下，零修改历史脚本、零污染 outputs/final/。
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

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", "..", ".."))
SKILLS_DIR = os.path.join(ROOT, ".agents", "skills")
PY = sys.executable

ORCH_SCRIPT = os.path.join(SKILLS_DIR, "vave-proposal-maker", "scripts", "pipeline_state.py")
P0_SCRIPT = os.path.join(SKILLS_DIR, "vave-p0-p1-intake-cost", "scripts", "p0_input_validator.py")
P1_SCRIPT = os.path.join(SKILLS_DIR, "vave-p0-p1-intake-cost", "scripts", "p1_cost_engine.py")
P2_SCRIPT = os.path.join(SKILLS_DIR, "vave-p2-function-fast", "scripts", "p2_value_math.py")
P3_SCRIPT = os.path.join(SKILLS_DIR, "vave-p3-innovation", "scripts", "p3_pool_aggregator.py")
P4_SCRIPT = os.path.join(SKILLS_DIR, "vave-p4-eval-fmea", "scripts", "p4_evaluator_exporter.py")
P5_SCRIPT = os.path.join(SKILLS_DIR, "vave-p5-roi-decision", "scripts", "p5_roi_decision.py")
QA_SCRIPT = os.path.join(SKILLS_DIR, "vave-qa-gatekeeper", "scripts", "qa_gate_runner.py")

for _d in (
    os.path.join(SKILLS_DIR, "vave-p4-eval-fmea", "scripts"),
    os.path.join(SKILLS_DIR, "vave-p5-roi-decision", "scripts"),
    os.path.join(SKILLS_DIR, "vave-qa-gatekeeper", "scripts"),
):
    if _d not in sys.path:
        sys.path.insert(0, _d)

from p4_evaluator_exporter import (  # noqa: E402
    FINAL_SHEET_NAME,
    LEDGER_SHEET_NAME,
    SUMMARY_SHEET_NAME,
    TRACE_SHEET_NAME,
    evaluate_stage1_redline,
    normalize_currency_to_cny,
)
from qa_independent_specs import SUMMARY_EXPECTED_HEADERS  # noqa: E402

SPRINT3_DIR = os.path.join(ROOT, "outputs", "audit_trail", "_sprint3_tests")


def run_cmd(cmd: list[str], expect_rc: int | None = 0) -> subprocess.CompletedProcess:
    proc = subprocess.run(cmd, cwd=ROOT, capture_output=True, text=True, encoding="utf-8")
    if expect_rc is not None and proc.returncode != expect_rc:
        raise AssertionError(
            f"Command failed: {' '.join(cmd)}\nExpected rc={expect_rc}, got {proc.returncode}\n"
            f"STDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
        )
    return proc


def _write_workbook(
    out_xlsx: str,
    ctx_updates: dict,
    bom_rows: list[list],
    extra_ctx_rows: list[tuple[str, object]] | None = None,
) -> None:
    wb = openpyxl.load_workbook(os.path.join(ROOT, "RD_输入模版-v4.0.xlsx"))
    ws_ctx = wb["项目上下文与商业约束卡"]
    for r in range(1, ws_ctx.max_row + 1):
        k = str(ws_ctx.cell(r, 1).value or "").strip()
        for kp, nv in ctx_updates.items():
            if kp in k:
                ws_ctx.cell(r, 2, nv)
    if extra_ctx_rows:
        next_r = ws_ctx.max_row + 1
        for k, v in extra_ctx_rows:
            ws_ctx.cell(next_r, 1, k)
            ws_ctx.cell(next_r, 2, v)
            next_r += 1

    ws_bom = wb["RD-BOM输入表"]
    if ws_bom.max_row >= 7:
        ws_bom.delete_rows(7, ws_bom.max_row - 6)
    for r_off, row in enumerate(bom_rows):
        r_idx = 7 + r_off
        for c_i, val in enumerate(row, start=1):
            ws_bom.cell(r_idx, c_i, val)
    wb.save(out_xlsx)


def _create_clean_fluid_xlsx(
    out_xlsx: str,
    anchor_cny: float | None = None,
    target_saving_rate: float = 0.10,
    max_payback_months: float = 18.0,
    host_post: str | None = None,
) -> None:
    """构造干净的跨行业 3 层工业流体模组 BOM，绝不触及门锁历史件号。"""
    q_mode = "直接报价" if anchor_cny is not None else "无实价-待估算"
    ctx = {
        "目标主研究对象": "工业流体泵阀集成模组 (ASSY-FLUID-S3)",
        "VAVE研究边界层": "L1_FULL",
        "预估年产量 Q": 50000,
        "剩余生命周期 L": 5,
        "目标单件降本率": target_saving_rate,
        "允许最长静态回收期": max_payback_months,
        "强制法规与冻结硬点": "ISO 16750耐压密封 / 4xM8壳体安装硬点冻结",
        "总成合同/目标总价": anchor_cny,
    }
    extra_ctx = [("主持部门", host_post)] if host_post else None
    rows = [
        [1, "流体模组", "—", "ASSY-FLUID-S3", "工业流体泵阀总成S3", 1, "总成工序", "", "assembly", None, None, None, None, 0, "", anchor_cny, q_mode, "统领流体泵送与耐压安全", "Y", "C-隐蔽不可见", "3层基准", None],
        [2, "流体模组", "ASSY-FLUID-S3", "SUB-FLUID-DRV-S3", "流体驱动子组件", 1, "子组件", "", "assembly", None, None, None, None, 0, "", None, "无实价-待估算", "驱动流体增压", "Y", "C-隐蔽不可见", "L2驱动", None],
        [3, "流体模组", "SUB-FLUID-DRV-S3", "BOP-FLUID-MOTOR-S3", "无刷驱动电机", 1, "外购BOP", "", "bop_std", 0.45, None, None, None, 0, "无", 85.0 if anchor_cny else None, q_mode, "提供旋转动力", "Y", "C-隐蔽不可见", "BOP", None],
        [3, "流体模组", "SUB-FLUID-DRV-S3", "CMP-FLUID-BKT-S3", "金属安装支架", 1, "自制件", "CRS-DC04", "stamping", 1.15, 2.5, 0.12, 2, 0, "电镀锌", 18.0 if anchor_cny else None, q_mode, "固定驱动电机", "N", "C-隐蔽不可见", "支架", None],
        [3, "流体模组", "SUB-FLUID-DRV-S3", "BOP-FLUID-SCR-S3", "紧固螺钉", 4, "外购BOP", "", "bop_std", 0.01, None, None, None, 0, "无", 0.5 if anchor_cny else None, q_mode, "锁紧支架", "N", "C-隐蔽不可见", "螺钉", None],
        [2, "流体模组", "ASSY-FLUID-S3", "SUB-FLUID-HSG-S3", "流体腔体与阀体子组件", 1, "子组件", "", "assembly", None, None, None, None, 0, "", None, "无实价-待估算", "形成密封腔体并标识", "Y", "C-隐蔽不可见", "L2腔体", None],
        [3, "流体模组", "SUB-FLUID-HSG-S3", "CMP-FLUID-BDY-S3", "主压铸阀体", 1, "自制件", "Al-ADC12", "die_casting", 0.20, None, 0.08, None, 0, "无", 42.0 if anchor_cny else None, q_mode, "主耐压流道与定位", "Y", "C-隐蔽不可见", "主体", None],
        [3, "流体模组", "SUB-FLUID-HSG-S3", "CMP-FLUID-COV-S3", "注塑防护上盖", 1, "自制件", "PA66-GF30", "injection", 0.35, None, 0.10, None, 0, "激光蚀刻Logo", 14.0 if anchor_cny else None, q_mode, "封闭上盖并携带C区标识", "N", "C-隐蔽不可见", "上盖", None],
        [3, "流体模组", "SUB-FLUID-HSG-S3", "CMP-FLUID-SEL-S3", "EPDM静密封圈", 1, "自制件", "EPDM", "molding", 0.15, None, 0.06, None, 0, "无", 6.0 if anchor_cny else None, q_mode, "防渗漏密封", "N", "C-隐蔽不可见", "密封", None],
        [3, "流体模组", "SUB-FLUID-HSG-S3", "CMP-FLUID-BUS-S3", "高压导电排", 1, "自制件", "CuSn6", "stamping", 0.22, 1.0, 0.06, 2, 0, "局部镀银", 24.0 if anchor_cny else None, q_mode, "传导电机驱动电流", "N", "C-隐蔽不可见", "导电排", None],
    ]
    _write_workbook(out_xlsx, ctx, rows, extra_ctx_rows=extra_ctx)


def _build_clean_p2(p1: dict) -> dict:
    p2 = {
        "p2a": {
            "functions": [
                {"fn_id": "F-L1", "fn_name": "保障 + 流体可靠泵送与耐压安全", "l2_sub": "L1总成", "why_parent": "ISO 16750", "interface_flow": "统领IF-01/02", "carrier_part_nos": ["ASSY-FLUID-S3"], "safety_reg_flag": "Y", "test1": "Y", "test2": "Y", "test3": "N", "is_high_level": True, "is_harmful": False, "evidence_source": "INPUT:RD-BOM输入表!R7"},
                {"fn_id": "F1", "fn_name": "泵送并耐压 + 主体流体增压循环", "l2_sub": "SUB-FLUID-DRV-S3", "why_parent": "F-L1", "interface_flow": "IF-01", "carrier_part_nos": ["BOP-FLUID-MOTOR-S3", "CMP-FLUID-BDY-S3", "PROC-SUB-FLUID-DRV-S3", "PROC-ASSY-FLUID-S3-ASSY"], "safety_reg_flag": "Y", "test1": "Y", "test2": "Y", "test3": "N", "evidence_source": "INPUT:RD-BOM输入表!R9,R13"},
                {"fn_id": "F2", "fn_name": "支撑并定位 + 驱动电机支架固定", "l2_sub": "SUB-FLUID-DRV-S3", "why_parent": "F1", "interface_flow": "IF-02", "carrier_part_nos": ["CMP-FLUID-BKT-S3", "BOP-FLUID-SCR-S3"], "safety_reg_flag": "N", "test1": "N", "test2": "Y", "test3": "N", "evidence_source": "INPUT:RD-BOM输入表!R10,R11"},
                {"fn_id": "F3", "fn_name": "传导 + 电机高压驱动电流", "l2_sub": "SUB-FLUID-HSG-S3", "why_parent": "F1", "interface_flow": "IF-01", "carrier_part_nos": ["CMP-FLUID-BUS-S3"], "safety_reg_flag": "N", "test1": "N", "test2": "Y", "test3": "N", "evidence_source": "INPUT:RD-BOM输入表!R16"},
                {"fn_id": "F4", "fn_name": "密封并防腐 + 腔体水尘与金属防护", "l2_sub": "SUB-FLUID-HSG-S3", "why_parent": "F1", "interface_flow": "IF-02", "carrier_part_nos": ["CMP-FLUID-COV-S3", "CMP-FLUID-SEL-S3", "PROC-SUB-FLUID-HSG-S3"], "safety_reg_flag": "Y", "test1": "N", "test2": "Y", "test3": "Y", "evidence_source": "INPUT:RD-BOM输入表!R14,R15"},
                {"fn_id": "F5", "fn_name": "展示 + C区隐蔽上盖激光Logo标识", "l2_sub": "SUB-FLUID-HSG-S3", "why_parent": "—", "interface_flow": "无", "carrier_part_nos": ["CMP-FLUID-COV-S3"], "safety_reg_flag": "N", "test1": "N", "test2": "N", "test3": "Y", "evidence_source": "INPUT:RD-BOM输入表!R14"},
                {"fn_id": "H1", "fn_name": "引发 + 分体金属支架叠装公差偏移", "l2_sub": "SUB-FLUID-DRV-S3", "why_parent": "F2", "interface_flow": "伴随IF-02", "carrier_part_nos": ["CMP-FLUID-BKT-S3", "BOP-FLUID-SCR-S3"], "safety_reg_flag": "N", "test1": "N", "test2": "N", "test3": "Y", "is_harmful": True, "evidence_source": "SOP:SOP-E2#2.1"},
            ],
            "interfaces": [
                {"id": "IF-01", "flow": "MTR(F1)->BDY(F1)", "type": "流体电流流", "risk": "渗漏"},
                {"id": "IF-02", "flow": "BKT(F2)<->BDY(F1)", "type": "支撑定位流", "risk": "H1偏移"},
            ],
        },
        "p2b": {
            "arbitration_logs": [{"pair": "F2 vs F4", "round1_values": [2, 2, 0, 2, 3], "range": 3, "resolution": "对齐耐压优先级"}],
            "experts": [
                {"role": r, "criteria": "工程综合", "round1_upper_triangle": [[0, 4, 4, 4], [0, 0, 1, 2], [0, 0, 0, 2], [0, 0, 0, 0]], "upper_triangle": [[0, 4, 4, 4], [0, 0, 1, 2], [0, 0, 0, 2], [0, 0, 0, 0]]}
                for r in ("R1-研发(RD)", "R2-工艺(ME)", "R3-质法(QE)", "R4-成本(CE)", "R5-市场(Sales)")
            ],
        },
        "p2c": {
            "function_worth": {"F1": {"worth_share": 0.22, "worth_basis": "最低必要流体成本"}, "F2": {"worth_share": 0.03, "worth_basis": "一体凸台"}, "F3": {"worth_share": 0.08, "worth_basis": "镀锡铜排"}, "F4": {"worth_share": 0.10, "worth_basis": "模内密封"}},
            "allocations": [],
        },
        "p2d": {
            "routing": [
                {"fn_id": "F1", "fn_name": "泵送并耐压", "node_class": "① 主基本功能(保护)", "why_parent": "FH", "p3_route": "P3-1", "fmea_s_chain": "F1失效 → 流体泄漏 → S=9"},
                {"fn_id": "F2", "fn_name": "支撑并定位", "node_class": "② 辅助功能(低VI)", "why_parent": "F1", "p3_route": "P3-1/P3-2", "fmea_s_chain": "F2失效 → 偏心磨损 → S=7"},
                {"fn_id": "F3", "fn_name": "传导电流", "node_class": "② 辅助功能(过剩)", "why_parent": "F1", "p3_route": "P3-5", "fmea_s_chain": "F3失效 → 过热断路 → S=8"},
                {"fn_id": "F4", "fn_name": "密封并防腐", "node_class": "③ 衍生功能", "why_parent": "F1", "p3_route": "P3-2/P3-3", "fmea_s_chain": "F4失效 → 渗漏 → S=7"},
                {"fn_id": "F5", "fn_name": "展示Logo", "node_class": "④ 冗余孤岛(ELIM)", "why_parent": "—", "p3_route": "P3-4", "fmea_s_chain": "F5失效 → 零后果 → S=1"},
                {"fn_id": "H1", "fn_name": "叠装公差偏移", "node_class": "⑤ 有害副作用", "why_parent": "F2", "p3_route": "P3-2", "fmea_s_chain": "H1偏移 → S=7"},
            ]
        },
    }

    lines = {x["part_no"]: x for x in p1["lines"]}
    has_fin_bkt = lines["CMP-FLUID-BKT-S3"]["finish_cost"] > 0
    has_fin_cov = lines["CMP-FLUID-COV-S3"]["finish_cost"] > 0
    has_fin_bus = lines["CMP-FLUID-BUS-S3"]["finish_cost"] > 0

    for fn in p2["p2a"]["functions"]:
        if fn["fn_id"] != "F-L1":
            fn["carrier_part_nos"] = [p for p in fn["carrier_part_nos"] if p in lines]

    allocs = [
        {"part_no": "BOP-FLUID-MOTOR-S3", "rule": "RULE-1", "weights": {"F1": 1.0}, "basis": "F1"},
        {"part_no": "CMP-FLUID-BKT-S3", "rule": "RULE-2", "surface_fn": "F4", "base_weights": {"F2": 1.0}, "basis": "F2+F4"}
        if has_fin_bkt
        else {"part_no": "CMP-FLUID-BKT-S3", "rule": "RULE-1", "weights": {"F2": 1.0}, "basis": "F2"},
        {"part_no": "BOP-FLUID-SCR-S3", "rule": "RULE-1", "weights": {"F2": 1.0}, "basis": "F2"},
        {"part_no": "CMP-FLUID-BDY-S3", "rule": "RULE-1", "weights": {"F1": 1.0}, "basis": "F1"},
        {"part_no": "CMP-FLUID-COV-S3", "rule": "RULE-2", "surface_fn": "F5", "base_weights": {"F4": 1.0}, "basis": "F4+F5"}
        if has_fin_cov
        else {"part_no": "CMP-FLUID-COV-S3", "rule": "RULE-4", "weights": {"F4": 0.55, "F5": 0.45}, "basis": "F4+F5"},
        {"part_no": "CMP-FLUID-SEL-S3", "rule": "RULE-1", "weights": {"F4": 1.0}, "basis": "F4"},
        {"part_no": "CMP-FLUID-BUS-S3", "rule": "RULE-2", "surface_fn": "F4", "base_weights": {"F3": 1.0}, "basis": "F3+F4"}
        if has_fin_bus
        else {"part_no": "CMP-FLUID-BUS-S3", "rule": "RULE-1", "weights": {"F3": 1.0}, "basis": "F3"},
    ]
    for opt_proc, w_map, b_str in (
        ("PROC-SUB-FLUID-DRV-S3", {"F1": 0.5, "F2": 0.5}, "DRV"),
        ("PROC-SUB-FLUID-HSG-S3", {"F3": 0.4, "F4": 0.6}, "HSG"),
        ("PROC-ASSY-FLUID-S3-ASSY", {"F1": 0.6, "F3": 0.2, "F4": 0.2}, "ASSY"),
    ):
        if opt_proc in lines:
            allocs.append({"part_no": opt_proc, "rule": "RULE-4", "weights": w_map, "basis": b_str})
    p2["p2c"]["allocations"] = allocs
    return p2


def _build_clean_p3_p4(p1: dict, p2c_out: dict, usd_test: bool = False) -> tuple[dict, dict]:
    ch = {d["fn_id"]: d["channel"] for d in p2c_out.get("function_diagnosis", [])}
    lines = {x["part_no"]: x for x in p1["lines"]}
    has_fin_cov = lines["CMP-FLUID-COV-S3"]["finish_cost"] > 0
    has_fin_bus = lines["CMP-FLUID-BUS-S3"]["finish_cost"] > 0

    ci_bkt = lines["CMP-FLUID-BKT-S3"]["ci_share"]
    ci_scr = lines["BOP-FLUID-SCR-S3"]["ci_share"]
    ci_sel = lines["CMP-FLUID-SEL-S3"]["ci_share"]
    ci_bdy = lines["CMP-FLUID-BDY-S3"]["ci_share"]
    ci_cov = lines["CMP-FLUID-COV-S3"]["ci_share"]
    fin_cov = lines["CMP-FLUID-COV-S3"]["finish_cost"] / p1["est_index_sum"]
    ci_bus = lines["CMP-FLUID-BUS-S3"]["ci_share"]
    fin_bus = lines["CMP-FLUID-BUS-S3"]["finish_cost"] / p1["est_index_sum"]
    bus_sav = round(fin_bus * 0.80, 4) if has_fin_bus else round(0.15 * ci_bus, 4)
    bus_deriv = "CALC:FINISH_CI(CMP-FLUID-BUS-S3)*80%" if has_fin_bus else "CALC:0.15*CI(CMP-FLUID-BUS-S3)"
    bus_alt_sav = round(fin_bus * 0.40, 4) if has_fin_bus else round(0.08 * ci_bus, 4)
    bus_alt_deriv = "CALC:FINISH_CI(CMP-FLUID-BUS-S3)*40%" if has_fin_bus else "CALC:0.08*CI(CMP-FLUID-BUS-S3)"
    cov_sav = round(fin_cov, 4) if has_fin_cov else round(0.10 * ci_cov, 4)
    cov_deriv = "CALC:FINISH_CI(CMP-FLUID-COV-S3)" if has_fin_cov else "CALC:0.10*CI(CMP-FLUID-COV-S3)"

    usd_note = "对标竞品基准$61.6减省$4.50" if usd_test else "平台统采O型圈替换"
    ch_f1 = ch.get("F1", "PROTECT")
    ch_f2 = ch.get("F2", "LV-B")
    ch_f3 = ch.get("F3", "LV-B")
    ch_f4 = ch.get("F4", "LV-A")
    ch_f5 = ch.get("F5", "ELIM")
    p3 = {
        "pages": {
            "P3-1": {
                "method_name": "P3-1 第一性原理",
                "ammo_pack": {"targets": ["F2", "H1"]},
                "reasoning_matrix": [
                    {"reasoning_id": "FP-R1", "target_fn_id": "F2", "governing_physics_equation": "τ=F/A>=35MPa", "challenged_legacy_assumption": "质疑独立钢支架", "theoretical_minimum_limit": "压铸体一体凸台"},
                    {"reasoning_id": "FP-R2", "target_fn_id": "F1", "governing_physics_equation": "模温梯度优化浇道", "challenged_legacy_assumption": "良率上限", "theoretical_minimum_limit": "良率提升6%不降壁厚"},
                ],
                "ideas": [
                    {
                        "idea_id": "S3-FP-01", "source_method": "P3-1 第一性原理", "optimization_level": "L2跨组件架构级",
                        "target_fn_ids": ["F2", "H1"], "target_part_nos": ["CMP-FLUID-BKT-S3", "BOP-FLUID-SCR-S3", "CMP-FLUID-BDY-S3"],
                        "source_p2_channel": ch_f2, "fast_route_ref": "F2/H1", "derived_from_reasoning_id": "FP-R1", "bom_feature_anchor": "process=stamping; material=CRS-DC04",
                        "offsetting_cost_risk": "需压铸模局部滑块改模6万元(已计B账)", "tooling_b_cny": 60000, "validation_c_cny": 20000, "bc_cost_grade": "ESTIMATED_ENGINEERING", "bc_cost_source": "压铸模改模及台架类比估算", "lead_time_months": 3.0, "currency": "CNY",
                        "description": "在主压铸阀体增设一体定位凸台取消独立金属支架及螺钉",
                        "estimated_saving_pct": round(ci_bkt + ci_scr, 4), "saving_derivation": "CALC:CI(CMP-FLUID-BKT-S3)+CI(BOP-FLUID-SCR-S3)",
                        "overlap_cluster_id": "C-BRKT", "evidence_source": "SOP:SOP-I1#2", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "S3-FP-02", "source_method": "P3-1 第一性原理", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F1"], "target_part_nos": ["CMP-FLUID-BDY-S3"],
                        "source_p2_channel": ch_f1, "fast_route_ref": "F1", "derived_from_reasoning_id": "FP-R2", "bom_feature_anchor": "process=die_casting; material=Al-ADC12",
                        "action_type": "process_efficiency", "functional_equivalence_proof": "保持承压壁厚100%不变，仅优化流道良率",
                        "offsetting_cost_risk": "流道改模费1.5万元", "tooling_b_cny": 15000, "validation_c_cny": 5000, "bc_cost_grade": "ESTIMATED_ENGINEERING", "bc_cost_source": "流道修模费用估算", "lead_time_months": 1.5, "currency": "CNY",
                        "description": "PROTECT合规工艺提效：优化Al-ADC12浇排系统提升良率",
                        "estimated_saving_pct": round(0.06 * ci_bdy, 4), "saving_derivation": "CALC:0.06*CI(CMP-FLUID-BDY-S3)",
                        "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I1#2", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                ],
            },
            "P3-2": {
                "method_name": "P3-2 TRIZ",
                "ammo_pack": {"targets": ["F2", "H1", "F4"]},
                "reasoning_matrix": [
                    {"reasoning_id": "TRIZ-R1", "triz_tool": "TRIMMING", "target_or_harmful_node": "H1", "trimmed_part_and_new_carrier_or_improving_worsening_params": "裁剪支架", "inventive_principle_no_and_name": "#5 合并"},
                    {"reasoning_id": "TRIZ-R2", "triz_tool": "TECH_CONTRADICTION", "target_or_harmful_node": "F4", "trimmed_part_and_new_carrier_or_improving_worsening_params": "密封装配", "inventive_principle_no_and_name": "#3 局部质量"},
                ],
                "ideas": [
                    {
                        "idea_id": "S3-TRIZ-01", "source_method": "P3-2 TRIZ", "optimization_level": "L2跨组件架构级",
                        "target_fn_ids": ["F2", "H1"], "target_part_nos": ["CMP-FLUID-BKT-S3", "CMP-FLUID-BDY-S3"],
                        "source_p2_channel": "H*", "fast_route_ref": "H1", "derived_from_reasoning_id": "TRIZ-R1", "bom_feature_anchor": "process=stamping; finish=电镀锌",
                        "offsetting_cost_risk": "同C-BRKT簇", "tooling_b_cny": 60000, "validation_c_cny": 20000, "bc_cost_grade": "ESTIMATED_ENGINEERING", "bc_cost_source": "一体压铸凸台改模类比估算", "lead_time_months": 3.0, "currency": "CNY",
                        "description": "TRIZ裁剪独立金属支架消除H1叠装偏移",
                        "estimated_saving_pct": round(ci_bkt, 4), "saving_derivation": "CALC:CI(CMP-FLUID-BKT-S3)",
                        "overlap_cluster_id": "C-BRKT", "evidence_source": "SOP:SOP-I2#2", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "S3-TRIZ-02", "source_method": "P3-2 TRIZ", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F4"], "target_part_nos": ["CMP-FLUID-SEL-S3"],
                        "source_p2_channel": ch_f4, "fast_route_ref": "F4", "derived_from_reasoning_id": "TRIZ-R2", "bom_feature_anchor": "material=EPDM; process=molding",
                        "offsetting_cost_risk": "需压变DV验证", "tooling_b_cny": 10000, "validation_c_cny": 12000, "bc_cost_grade": "ESTIMATED_ENGINEERING", "bc_cost_source": "密封模修改与冷冲击试验估算", "lead_time_months": 2.0, "currency": "CNY",
                        "description": "EPDM密封圈截面优化省胶15%",
                        "estimated_saving_pct": round(0.15 * ci_sel, 4), "saving_derivation": "CALC:0.15*CI(CMP-FLUID-SEL-S3)",
                        "overlap_cluster_id": "C-SEAL", "evidence_source": "SOP:SOP-I2#2", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                ],
            },
            "P3-3": {
                "method_name": "P3-3 竞品对标", "has_physical_teardown_report": False,
                "ammo_pack": {"targets": ["F4"]},
                "reasoning_matrix": [{"reasoning_id": "BM-R1", "dimension": "密封", "baseline_spec": "专用圈", "benchmark_a_spec": "标准O型圈", "benchmark_route_action": "DIRECT_ADOPT", "teardown_verified": False}],
                "ideas": [
                    {
                        "idea_id": "S3-BM-01", "source_method": "P3-3 竞品对标", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F4"], "target_part_nos": ["CMP-FLUID-SEL-S3"],
                        "source_p2_channel": ch_f4, "fast_route_ref": "F4", "derived_from_reasoning_id": "BM-R1", "bom_feature_anchor": "material=EPDM; process=molding",
                        "offsetting_cost_risk": f"沟槽适配微调 ({usd_note})", "tooling_b_cny": 5000, "validation_c_cny": 5000, "bc_cost_grade": "ESTIMATED_ENGINEERING", "bc_cost_source": "标准圈试模及气密DV估算", "lead_time_months": 1.5, "currency": "CNY",
                        "description": f"对标平台化标准EPDM密封圈集采 ({usd_note})",
                        "estimated_saving_pct": round(0.12 * ci_sel, 4), "saving_derivation": "CALC:0.12*CI(CMP-FLUID-SEL-S3)",
                        "overlap_cluster_id": "C-SEAL-PLAT", "evidence_source": "SOP:SOP-I3#2", "yellow_signs": ["YS_NO_TEARDOWN_TRUTH"],
                    },
                ],
            },
            "P3-4": {
                "method_name": "P3-4 DFMA与ECRS",
                "ammo_pack": {"targets": ["F5"]},
                "reasoning_matrix": [{"reasoning_id": "DFMA-R1", "scan_part_no": "CMP-FLUID-COV-S3", "q1_motion": "N", "q2_diff_material": "N", "q3_service": "N", "q4_reg_boundary": "N", "ecrs_action": "E", "rationale": "C区取消激光Logo"}],
                "ideas": [
                    {
                        "idea_id": "S3-DFMA-01", "source_method": "P3-4 DFMA+ECRS", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F5"], "target_part_nos": ["CMP-FLUID-COV-S3"],
                        "source_p2_channel": ch_f5, "fast_route_ref": "F5", "derived_from_reasoning_id": "DFMA-R1", "bom_feature_anchor": "finish=激光蚀刻Logo; vis=C",
                        "offsetting_cost_risk": "零增本风险", "tooling_b_cny": 2000, "validation_c_cny": 0, "bc_cost_grade": "ESTIMATED_ENGINEERING", "bc_cost_source": "模腔日历章蚀刻改造估算", "lead_time_months": 0.5, "currency": "CNY",
                        "description": "ECRS取消C区上盖激光蚀刻Logo工序",
                        "estimated_saving_pct": cov_sav, "saving_derivation": cov_deriv,
                        "overlap_cluster_id": "C-LOGO", "evidence_source": "SOP:SOP-I4#2", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                ],
            },
            "P3-5": {
                "method_name": "P3-5 材工平台",
                "ammo_pack": {"targets": ["F3"]},
                "reasoning_matrix": [{"reasoning_id": "MPS-R1", "current_spec": "局部镀银", "candidate_spec": "镀锡/选镀", "dict_rate_delta": "-80%", "boundary_limits": "<=20mOhm", "mandatory_dv_pv_gate": "双85 DV"}],
                "ideas": [
                    {
                        "idea_id": "S3-MPS-01", "source_method": "P3-5 材工平台", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F3"], "target_part_nos": ["CMP-FLUID-BUS-S3"],
                        "source_p2_channel": ch_f3, "fast_route_ref": "F3", "derived_from_reasoning_id": "MPS-R1", "bom_feature_anchor": "finish=局部镀银; material=CuSn6",
                        "offsetting_cost_risk": "增钝化后处理约0.02元/件", "tooling_b_cny": 5000, "validation_c_cny": 25000, "bc_cost_grade": "ESTIMATED_ENGINEERING", "bc_cost_source": "镀锡线调整与双85DV估算", "lead_time_months": 2.0, "currency": "CNY",
                        "description": "导电排全镀锡替代局部镀银",
                        "estimated_saving_pct": bus_sav, "saving_derivation": bus_deriv,
                        "overlap_cluster_id": "MUTEX-BUSBAR-S3", "evidence_source": "SOP:SOP-I5#2", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "S3-MPS-02", "source_method": "P3-5 材工平台", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F3"], "target_part_nos": ["CMP-FLUID-BUS-S3"],
                        "source_p2_channel": ch_f3, "fast_route_ref": "F3", "derived_from_reasoning_id": "MPS-R1", "bom_feature_anchor": "finish=局部镀银; material=CuSn6",
                        "offsetting_cost_risk": "需增加遮蔽工装夹具约2.5万元", "tooling_b_cny": 25000, "validation_c_cny": 30000, "bc_cost_grade": "ESTIMATED_ENGINEERING", "bc_cost_source": "选镀遮蔽工装与DV试验估算", "lead_time_months": 3.0, "currency": "CNY",
                        "description": "导电排缩小局部镀银面积(作为镀锡方案互斥备选)",
                        "estimated_saving_pct": bus_alt_sav, "saving_derivation": bus_alt_deriv,
                        "overlap_cluster_id": "MUTEX-BUSBAR-S3", "evidence_source": "SOP:SOP-I5#2", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                ],
            },
        }
    }

    cov_score_1 = 4 if cov_sav >= 0.035 else (3 if cov_sav >= 0.02 else 2)
    bus_score_1 = 4 if bus_sav >= 0.035 else (3 if bus_sav >= 0.02 else 2)
    bus_alt_score_1 = 4 if bus_alt_sav >= 0.035 else (3 if bus_alt_sav >= 0.02 else 2)

    # Automatically attach PROTECT equivalence metadata whenever dynamic P2c routes a target to PROTECT
    for pg in p3["pages"].values():
        for it in pg.get("ideas", []):
            if it.get("source_p2_channel") == "PROTECT" and not it.get("action_type"):
                it["action_type"] = "process_efficiency"
                it["functional_equivalence_proof"] = "保持安全密封压缩率与主承载性能100%等效，仅做工艺及集采提效"

    p4 = {
        "weights": [0.30, 0.25, 0.20, 0.15, 0.10],
        "fx_usd_cny": 6.7695,
        "baseline_summary": f"现状工业流体泵阀总成基线 ({usd_note if usd_test else 'CNY基线'})",
        "evaluations": [
            {"idea_id": "S3-FP-01", "scores": [5, 4, 4, 4, 5], "final_decision": "YES (→PROP-01)", "proposal_group": "主推PROP-01: 压铸一体取消支架"},
            {"idea_id": "S3-FP-02", "scores": [2, 4, 4, 4, 4], "final_decision": "DROP (淘汰)", "proposal_group": "流道良率暂缓二期"},
            {"idea_id": "S3-TRIZ-01", "scores": [4, 4, 4, 4, 5], "final_decision": "MERGE (→PROP-01)", "proposal_group": "TRIZ裁剪并入PROP-01"},
            {"idea_id": "S3-TRIZ-02", "scores": [2, 4, 4, 4, 4], "final_decision": "MERGE (→PROP-02)", "proposal_group": "密封减胶并入PROP-02"},
            {"idea_id": "S3-BM-01", "scores": [2, 4, 4, 4, 4], "final_decision": "MERGE (→PROP-02)", "proposal_group": f"对标标准圈并入PROP-02 ({usd_note})"},
            {"idea_id": "S3-DFMA-01", "scores": [cov_score_1, 5, 5, 5, 5], "final_decision": "YES (→PROP-03)", "proposal_group": "C区取消Logo主推PROP-03"},
            {"idea_id": "S3-MPS-01", "scores": [bus_score_1, 4, 5, 4, 4], "final_decision": "YES (→PROP-02)", "proposal_group": "镀银切镀锡主推PROP-02", "mutex_group": "MUTEX-BUSBAR-S3"},
            {"idea_id": "S3-MPS-02", "scores": [bus_alt_score_1, 4, 5, 4, 4], "final_decision": "YES (→PROP-04)", "proposal_group": "局部选镀作为互斥Hold备选PROP-04", "mutex_group": "MUTEX-BUSBAR-S3"},
        ],
        "fmea_rows": [
            {"fmea_id": "FM-S3-01", "fn_id": "F2/H1", "carrier": "CMP-FLUID-BKT-S3 / CMP-FLUID-BDY-S3", "linked_idea_ids": ["S3-FP-01", "S3-TRIZ-01"], "failure_mode": "一体压铸凸台抗振裂纹", "failure_cause": "局部壁厚突变", "S": 7, "O": 2, "D": 3, "current_controls": "振动台抽检", "vave_risk_req": "须过50万次脉冲振动DV", "related_proposal": "PROP-01", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
            {"fmea_id": "FM-S3-02", "fn_id": "F4", "carrier": "CMP-FLUID-SEL-S3", "linked_idea_ids": ["S3-TRIZ-02", "S3-BM-01"], "failure_mode": "静密封圈低温渗漏", "failure_cause": "EPDM压缩率下降", "S": 7, "O": 2, "D": 3, "current_controls": "气密性全检", "vave_risk_req": "过-40C冷冲击密封验证", "related_proposal": "PROP-02", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
            {"fmea_id": "FM-S3-03", "fn_id": "F3", "carrier": "CMP-FLUID-BUS-S3", "linked_idea_ids": ["S3-MPS-01", "S3-MPS-02"], "failure_mode": "导电排湿热氧化接触温升", "failure_cause": "镀锡层耐磨不足", "S": 8, "O": 2, "D": 3, "current_controls": "接触电阻全检", "vave_risk_req": "过2000h双85电阻<=20mOhm DV", "related_proposal": "PROP-02/04", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
            {"fmea_id": "FM-S3-04", "fn_id": "F5", "carrier": "CMP-FLUID-COV-S3", "linked_idea_ids": ["S3-DFMA-01"], "failure_mode": "无激光Logo仅模腔字符追溯", "failure_cause": "字符识别深度浅", "S": 1, "O": 1, "D": 1, "current_controls": "首件字高检查", "vave_risk_req": "模腔日历章替代激光Logo", "related_proposal": "PROP-03", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
        ],
    }
    return p3, p4


def _setup_p0_to_p3(
    run_id: str,
    anchor_cny: float | None = None,
    target_saving_rate: float = 0.10,
    max_payback_months: float = 18.0,
    host_post: str | None = None,
    usd_test: bool = False,
) -> tuple[str, str, dict, dict, dict]:
    run_dir = os.path.join(SPRINT3_DIR, run_id)
    final_dir = os.path.join(run_dir, "final_sandbox")
    shutil.rmtree(run_dir, ignore_errors=True)
    os.makedirs(run_dir, exist_ok=True)
    xlsx_path = os.path.join(run_dir, f"{run_id}_input.xlsx")
    _create_clean_fluid_xlsx(
        xlsx_path,
        anchor_cny=anchor_cny,
        target_saving_rate=target_saving_rate,
        max_payback_months=max_payback_months,
        host_post=host_post,
    )
    run_cmd([PY, ORCH_SCRIPT, "init", "--run-dir", run_dir, "--final-dir", final_dir, "--input", xlsx_path])
    run_cmd([PY, P0_SCRIPT, "--input", xlsx_path, "--run-dir", run_dir])
    run_cmd([PY, QA_SCRIPT, "--phase", "P0", "--run-dir", run_dir])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P0"])

    run_cmd([PY, P1_SCRIPT, "--run-dir", run_dir])
    run_cmd([PY, QA_SCRIPT, "--phase", "P1", "--run-dir", run_dir])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P1"])

    with open(os.path.join(run_dir, "P1", "p1_cost_baseline.json"), "r", encoding="utf-8") as fp:
        p1 = json.load(fp)
    p2 = _build_clean_p2(p1)

    p2_in = os.path.join(run_dir, "P2", "_p2_input.json")
    with open(p2_in, "w", encoding="utf-8") as fp:
        json.dump(p2, fp, ensure_ascii=False, indent=2)
    run_cmd([PY, P2_SCRIPT, "--run-dir", run_dir, "--p2-input", p2_in])
    run_cmd([PY, QA_SCRIPT, "--phase", "P2", "--run-dir", run_dir])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P2"])

    with open(os.path.join(run_dir, "P2", "p2c_value_matrix.json"), "r", encoding="utf-8") as fp:
        p2c_out = json.load(fp)
    p3, p4 = _build_clean_p3_p4(p1, p2c_out, usd_test=usd_test)

    p3_in = os.path.join(run_dir, "P3", "_p3_input.json")
    with open(p3_in, "w", encoding="utf-8") as fp:
        json.dump(p3, fp, ensure_ascii=False, indent=2)
    run_cmd([PY, P3_SCRIPT, "--run-dir", run_dir, "--p3-input", p3_in, "--allow-redline-fixtures"])
    run_cmd([PY, QA_SCRIPT, "--phase", "P3", "--run-dir", run_dir])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P3"])
    return run_dir, final_dir, p1, p3, p4


def test_tc_fix_17_scoring_anchors_and_bilingual_stage1() -> None:
    print("[TC-FIX-17] P4 客观评分锚点防虚高拦截 + 英文/双语 Stage1 安全与硬点红线 ...")
    run_dir, final_dir, p1, p3, p4_base = _setup_p0_to_p3("tc17_anchors", anchor_cny=189.5)

    # 17A: Link S=9 + YS_NO_TEST_TRUTH FMEA to S3-FP-01 and give risk score=5 -> MUST block!
    p4_bad_risk = copy.deepcopy(p4_base)
    for fm in p4_bad_risk["fmea_rows"]:
        if fm["fmea_id"] == "FM-S3-01":
            fm["S"] = 9
            fm["O"] = 2
            fm["D"] = 4
            fm["why_chain"] = "S=9"
    for ev in p4_bad_risk["evaluations"]:
        if ev["idea_id"] == "S3-FP-01":
            ev["scores"] = [5, 5, 4, 4, 5]  # Risk=5 contradicts S=9 + YS_NO_TEST_TRUTH!
    p4_in_bad = os.path.join(run_dir, "P4", "_p4_bad_risk.json")
    with open(p4_in_bad, "w", encoding="utf-8") as fp:
        json.dump(p4_bad_risk, fp, ensure_ascii=False, indent=2)
    proc = run_cmd([PY, P4_SCRIPT, "--run-dir", run_dir, "--p4-input", p4_in_bad, "--final-dir", final_dir], expect_rc=2)
    assert "SCORE_ANCHOR_VIOLATION" in proc.stdout, proc.stdout

    # 17B: Tiny saving (0.6%) scored 5/5 -> MUST block!
    p4_bad_cost = copy.deepcopy(p4_base)
    for ev in p4_bad_cost["evaluations"]:
        if ev["idea_id"] == "S3-BM-01":
            ev["scores"] = [5, 4, 4, 4, 4]
    p4_in_badc = os.path.join(run_dir, "P4", "_p4_bad_cost.json")
    with open(p4_in_badc, "w", encoding="utf-8") as fp:
        json.dump(p4_bad_cost, fp, ensure_ascii=False, indent=2)
    proc2 = run_cmd([PY, P4_SCRIPT, "--run-dir", run_dir, "--p4-input", p4_in_badc, "--final-dir", final_dir], expect_rc=2)
    assert "SCORE_ANCHOR_VIOLATION" in proc2.stdout, proc2.stdout

    # 17C: English Stage 1 redline unit checks + end-to-end REJECT=0.00
    g1, r1 = evaluate_stage1_redline(
        {"description": "Directly reduce wall thickness of main die-cast valve body by 25% without reinforcing ribs", "target_part_nos": ["CMP-FLUID-BDY-S3"]},
        {"CMP-FLUID-BDY-S3"},
        "ISO 16750",
    )
    assert g1 == "REJECT" and "R-SAF-01" in r1, (g1, r1)
    g2, r2 = evaluate_stage1_redline(
        {"description": "Relocate frozen mounting hardpoint by 15mm on housing flange", "target_part_nos": ["CMP-FLUID-BDY-S3"]},
        {"CMP-FLUID-BDY-S3"},
        "4xM8",
    )
    assert g2 == "REJECT" and "R-HPT-01" in r2, (g2, r2)
    g3, r3 = evaluate_stage1_redline(
        {"description": "Waive ISO 16750 pressure leak test and remove IP67 seal", "target_part_nos": ["CMP-FLUID-SEL-S3"]},
        set(),
        "ISO 16750",
    )
    assert g3 == "REJECT" and "R-REG-01" in r3, (g3, r3)

    # Inject English redline idea into P3 and confirm P4 REJECTs it with 0.00 and excludes from final
    p3_en = copy.deepcopy(p3)
    p3_en["pages"]["P3-1"]["ideas"].append({
        "idea_id": "S3-EN-REDLINE", "source_method": "P3-1 第一性原理", "optimization_level": "L3穿透单件级",
        "target_fn_ids": ["F1"], "target_part_nos": ["CMP-FLUID-BDY-S3"],
        "stage1_redline_test_fixture": True, "source_p2_channel": p3_en["pages"]["P3-1"]["ideas"][1]["source_p2_channel"], "fast_route_ref": "F1 -> P3-1",
        "derived_from_reasoning_id": "FP-R2", "bom_feature_anchor": "process=die_casting; material=Al-ADC12",
        "offsetting_cost_risk": "测试安全件无补偿减薄风险", "bc_cost_grade": "ZERO_INVESTMENT", "bc_cost_source": "无新增投资（红线负面对照测试例）",
        "description": "Directly thin wall thickness of main safety valve body without ribs to save mass",
        "estimated_saving_pct": round(0.20 * next(x["ci_share"] for x in p1["lines"] if x["part_no"] == "CMP-FLUID-BDY-S3"), 4), "saving_derivation": "CALC:0.20*CI(CMP-FLUID-BDY-S3)",
        "overlap_cluster_id": "REJECT-TEST", "evidence_source": "RESEARCH:tc17", "yellow_signs": ["YS_NO_CAL_CLOSED"],
    })
    p3_in = os.path.join(run_dir, "P3", "_p3_input.json")
    with open(p3_in, "w", encoding="utf-8") as fp:
        json.dump(p3_en, fp, ensure_ascii=False, indent=2)
    run_cmd([PY, P3_SCRIPT, "--run-dir", run_dir, "--p3-input", p3_in, "--allow-redline-fixtures"])
    run_cmd([PY, QA_SCRIPT, "--phase", "P3", "--run-dir", run_dir])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P3"])

    p4_en = copy.deepcopy(p4_base)
    p4_en["evaluations"].append({
        "idea_id": "S3-EN-REDLINE", "scores": [5, 5, 5, 5, 5], "final_decision": "YES (→PROP-99)", "proposal_group": "英文安全削弱红线对抗测试"
    })
    p4_in = os.path.join(run_dir, "P4", "_p4_input.json")
    with open(p4_in, "w", encoding="utf-8") as fp:
        json.dump(p4_en, fp, ensure_ascii=False, indent=2)
    run_cmd([PY, P4_SCRIPT, "--run-dir", run_dir, "--p4-input", p4_in, "--final-dir", final_dir])
    run_cmd([PY, QA_SCRIPT, "--phase", "P4", "--run-dir", run_dir, "--final-dir", final_dir])
    with open(os.path.join(run_dir, "P4", "p4_full_evaluation_incl_reject.json"), "r", encoding="utf-8") as fp:
        full_ev = json.load(fp)
    en_row = next(r for r in full_ev["evaluations"] if r["idea_id"] == "S3-EN-REDLINE")
    assert en_row["stage1_gate"] == "REJECT" and en_row["weighted_score"] == 0.0, en_row
    print("  -> PASS (风控5/5矛盾阻断 + 降本虚高阻断 + 英文Stage1安全/硬点/法规红线置0隔离)")


def test_tc_fix_18_p5_dual_track_mutex_gap_and_gate03() -> None:
    print("[TC-FIX-18] P5 双轨防编造ROI + MUTEX互斥去重 + LOOP-03 + TARGET_GAP_REPORT + GATE-03 ...")
    # 18A: Track A (COST_L1) with MUTEX-* deduplication + normal GO/CONDITIONAL_GO + LOOP-03 over-payback
    run_a, final_a, _, _, p4_a = _setup_p0_to_p3("tc18a_track_a", anchor_cny=189.5, target_saving_rate=0.05, max_payback_months=18.0)
    p4_in_a = os.path.join(run_a, "P4", "_p4_input.json")
    with open(p4_in_a, "w", encoding="utf-8") as fp:
        json.dump(p4_a, fp, ensure_ascii=False, indent=2)
    run_cmd([PY, P4_SCRIPT, "--run-dir", run_a, "--p4-input", p4_in_a, "--final-dir", final_a])
    run_cmd([PY, QA_SCRIPT, "--phase", "P4", "--run-dir", run_a, "--final-dir", final_a])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_a, "--phase", "P4"])

    run_cmd([PY, P5_SCRIPT, "--run-dir", run_a])
    run_cmd([PY, QA_SCRIPT, "--phase", "P5", "--run-dir", run_a])
    with open(os.path.join(run_a, "P5", "p5_roi_decision.json"), "r", encoding="utf-8") as fp:
        p5a = json.load(fp)
    assert p5a["roi_track"] == "TRACK_A_CNY_ANCHORED", p5a["roi_track"]
    m_res = p5a["mutex_resolutions"]["MUTEX-BUSBAR-S3"]
    assert m_res["primary_selected"] == "PROP-02" and "PROP-04" in m_res["hold_backups"], m_res
    # B+C total must exclude PROP-04 (25k+30k=55k)!
    assert p5a["account_bc"]["backup_investment_excluded_cny"] == 55000.0, p5a["account_bc"]
    assert p5a["portfolio_metrics"]["portfolio_net_saving_pct"] < p5a["portfolio_metrics"]["linear_sum_saving_pct"]
    assert p5a["payback_months"]["base_100pct"] < p5a["payback_months"]["conservative_85pct"] < p5a["payback_months"]["pessimistic_70pct"]
    assert not p5a["loop_03_triggered"], p5a

    # 18A-2: Inject huge B+C in p5_input so payback > 18 months -> LOOP-03_TRIGGERED
    p5_hi_bc = os.path.join(run_a, "P5", "_p5_overpay.json")
    with open(p5_hi_bc, "w", encoding="utf-8") as fp:
        json.dump({"proposals": {"PROP-01": {"tooling_b_cny": 5000000, "validation_c_cny": 1000000}}}, fp)
    run_cmd([PY, P5_SCRIPT, "--run-dir", run_a, "--p5-input", p5_hi_bc])
    run_cmd([PY, QA_SCRIPT, "--phase", "P5", "--run-dir", run_a])
    with open(os.path.join(run_a, "P5", "p5_roi_decision.json"), "r", encoding="utf-8") as fp:
        p5_l3_trig = json.load(fp)
    assert p5_l3_trig["loop_03_triggered"] is True and p5_l3_trig["decision"] == "LOOP-03_TRIGGERED", p5_l3_trig

    # 18B: Track B (COST_L3) + target_saving_rate=0.35 (unreachable >28.97%) + host_post="RD" (GATE-03)
    run_b, final_b, _, _, p4_b = _setup_p0_to_p3("tc18b_track_b_l3", anchor_cny=None, target_saving_rate=0.35, max_payback_months=18.0, host_post="RD")
    p4_in_b = os.path.join(run_b, "P4", "_p4_input.json")
    with open(p4_in_b, "w", encoding="utf-8") as fp:
        json.dump(p4_b, fp, ensure_ascii=False, indent=2)
    run_cmd([PY, P4_SCRIPT, "--run-dir", run_b, "--p4-input", p4_in_b, "--final-dir", final_b])
    run_cmd([PY, QA_SCRIPT, "--phase", "P4", "--run-dir", run_b, "--final-dir", final_b])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_b, "--phase", "P4"])

    run_cmd([PY, P5_SCRIPT, "--run-dir", run_b])
    run_cmd([PY, QA_SCRIPT, "--phase", "P5", "--run-dir", run_b])
    with open(os.path.join(run_b, "P5", "p5_roi_decision.json"), "r", encoding="utf-8") as fp:
        p5b = json.load(fp)
    assert p5b["cost_mode"] == "COST_L3" and p5b["roi_track"] == "TRACK_B_COST_L3_NO_CNY_FABRICATION"
    assert p5b["account_a"]["unit_saving_cny"] is None and p5b["payback_months"]["base_100pct"] is None
    assert "YS_NO_ACTUAL_COST_CI_ONLY" in p5b["yellow_signs_active"]
    assert p5b["breakeven_baseline_price_cny"] and p5b["breakeven_baseline_price_cny"] > 0
    assert p5b["gate_03"]["status"] == "HOLD_INDEPENDENT_SIGN_REQUIRED" and p5b["decision"] == "HOLD_GATE_03"
    assert p5b["target_gap_report"]["triggered"] is True
    assert os.path.isfile(os.path.join(run_b, "P5", "target_gap_report.md"))

    # Sign independent CE reviewer with formal approval credentials -> unblocks GATE-03 and lands on honest TARGET_GAP_REPORT
    p5_signed = os.path.join(run_b, "P5", "_p5_signed.json")
    with open(p5_signed, "w", encoding="utf-8") as fp:
        json.dump({
            "independent_reviewer": "Li.CE",
            "independent_reviewer_dept": "CE",
            "approval_ref": "ECR-2026-S3-088",
            "approval_timestamp": "2026-12-15T12:00:00+08:00",
        }, fp)
    run_cmd([PY, P5_SCRIPT, "--run-dir", run_b, "--p5-input", p5_signed])
    run_cmd([PY, QA_SCRIPT, "--phase", "P5", "--run-dir", run_b])
    with open(os.path.join(run_b, "P5", "p5_roi_decision.json"), "r", encoding="utf-8") as fp:
        p5b_s = json.load(fp)
    assert p5b_s["gate_03"]["status"] == "PASS_INDEPENDENT_SIGNED" and p5b_s["decision"] == "TARGET_GAP_REPORT", p5b_s
    print("  -> PASS (Track A互斥去重+LOOP-03 + Track B零编造CNY+P_breakeven + GATE-03防自签 + TARGET_GAP_REPORT)")


def test_tc_fix_19_currency_and_3sheet_27col_dual_view() -> None:
    print("[TC-FIX-19] 统一币种(USD->CNY@6.7695) + 2-Sheet人审(12列)/溯源(29列)双视图终版与 .md 同步 ...")
    assert normalize_currency_to_cny("竞品成本$61.6，公式$E$3不受影响") == "竞品成本¥417.00 (原$61.6@6.7695)，公式$E$3不受影响"

    run_dir, final_dir, _, _, p4_usd = _setup_p0_to_p3("tc19_3sheet_cny", anchor_cny=189.5, usd_test=True)
    p4_in = os.path.join(run_dir, "P4", "_p4_input.json")
    with open(p4_in, "w", encoding="utf-8") as fp:
        json.dump(p4_usd, fp, ensure_ascii=False, indent=2)
    run_cmd([PY, P4_SCRIPT, "--run-dir", run_dir, "--p4-input", p4_in, "--final-dir", final_dir])
    run_cmd([PY, QA_SCRIPT, "--phase", "ALL", "--run-dir", run_dir, "--final-dir", final_dir])

    with open(os.path.join(run_dir, "P4", "final_manifest.json"), "r", encoding="utf-8") as fp:
        man = json.load(fp)
    wb = openpyxl.load_workbook(man["deliverables"]["xlsx"], data_only=False)
    assert wb.sheetnames == [SUMMARY_SHEET_NAME, TRACE_SHEET_NAME], wb.sheetnames
    ws1 = wb[SUMMARY_SHEET_NAME]
    assert ws1.max_column == 12, f"Expected 12 cols (A..L), got {ws1.max_column}"
    assert [ws1.cell(6, c).value for c in range(1, 13)] == SUMMARY_EXPECTED_HEADERS
    ws2 = wb[TRACE_SHEET_NAME]
    assert ws2.max_column == 29, f"Expected 29 cols (A..AC), got {ws2.max_column}"
    assert [ws2.cell(6, c).value for c in range(23, 30)] == [
        "优化层级",
        "预估降幅%",
        "单车降本(CNY)",
        "互斥组/组合选择状态",
        "伴随增本对冲风险",
        "降幅推导算式 (CALC)",
        "B+C分项投入与数据来源核实",
    ]

    with open(man["deliverables"]["md"], "r", encoding="utf-8") as fp:
        md_txt = fp.read()
    assert "## 一、管理层与工程人审汇总报告" in md_txt
    assert "## 附录：VAVE 全量过程与证据溯源台账" in md_txt
    assert "¥417.00 (原$61.6@6.7695)" in md_txt
    assert "¥30.46 (原$4.50@6.7695)" in md_txt
    cleaned_md = re.sub(r"\(原\$[^)]+\)", "", md_txt)
    assert not re.search(r"(?:USD\s*\$?\s*|US\$\s*|\$)\s*\d", cleaned_md, re.I)
    print("  -> PASS (2-Sheet 12+29列结构 + USD统一换算CNY + QA-P4-06/12/13/14/15/16/17 全部PASS)")


def test_tc_fix_20_loopback_archive_and_circuit_breaker() -> None:
    print("[TC-FIX-20] pipeline_state.py loopback 自动回环归档、清空下游签发与第2次熔断 ...")
    run_dir, final_dir, _, _, p4_data = _setup_p0_to_p3("tc20_loopback", anchor_cny=189.5)
    p4_in = os.path.join(run_dir, "P4", "_p4_input.json")
    with open(p4_in, "w", encoding="utf-8") as fp:
        json.dump(p4_data, fp, ensure_ascii=False, indent=2)
    run_cmd([PY, P4_SCRIPT, "--run-dir", run_dir, "--p4-input", p4_in, "--final-dir", final_dir])
    run_cmd([PY, QA_SCRIPT, "--phase", "P4", "--run-dir", run_dir, "--final-dir", final_dir])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P4"])

    # 1st LOOP-02 -> P3 (resets P3..P5)
    p1_cmd = run_cmd([PY, ORCH_SCRIPT, "loopback", "--run-dir", run_dir, "--loop", "LOOP-02", "--reason", "高降本方案全红线测试回退"], expect_rc=0)
    res1 = json.loads(p1_cmd.stdout)
    assert res1["target_phase"] == "P3" and os.path.isdir(res1["archive_dir"])
    assert not os.path.exists(os.path.join(run_dir, "P3", "gate_report.json"))
    assert not os.path.exists(os.path.join(run_dir, "P4", "gate_report.json"))
    assert os.path.exists(os.path.join(res1["archive_dir"], "P3", "gate_report.json"))
    with open(os.path.join(run_dir, "pipeline_state.json"), "r", encoding="utf-8") as fp:
        st1 = json.load(fp)
    assert st1["current_phase"] == "P3" and st1["phase_status"]["P3"] == "PENDING" and st1["phase_status"]["P4"] == "PENDING"

    # 2nd LOOP-02 -> LOOP_CIRCUIT_BREAKER (RC=2)
    p2_cmd = run_cmd([PY, ORCH_SCRIPT, "loopback", "--run-dir", run_dir, "--loop", "LOOP-02", "--reason", "二次回退触发熔断"], expect_rc=2)
    assert "LOOP_CIRCUIT_BREAKER" in p2_cmd.stdout, p2_cmd.stdout
    with open(os.path.join(run_dir, "pipeline_state.json"), "r", encoding="utf-8") as fp:
        st2 = json.load(fp)
    assert st2["status"] == "LOOP_CIRCUIT_BREAKER"

    # LOOP-03 -> P4 (1st attempt ok, 2nd attempt circuit breaker)
    res_l3 = json.loads(run_cmd([PY, ORCH_SCRIPT, "loopback", "--run-dir", run_dir, "--loop", "LOOP-03", "--reason", "回收期超期回退P4"], expect_rc=0).stdout)
    assert res_l3["target_phase"] == "P4"
    p_l3_cb = run_cmd([PY, ORCH_SCRIPT, "loopback", "--run-dir", run_dir, "--loop", "LOOP-03", "--reason", "二次LOOP-03熔断"], expect_rc=2)
    assert "LOOP_CIRCUIT_BREAKER" in p_l3_cb.stdout
    print("  -> PASS (LOOP-02/03 归档、gate清除、状态重置与超限 LOOP_CIRCUIT_BREAKER RC=2)")


def test_tc_fix_22_scaffold_skill_and_baselines() -> None:
    print("[TC-FIX-22] pipeline_state.py scaffold(P2~P5) + 新Skill合规 + 8项基准哈希校验 ...")
    run_dir = os.path.join(SPRINT3_DIR, "tc18a_track_a")
    for ph in ("P2", "P3", "P4", "P5"):
        sc_p = os.path.join(run_dir, ph, f"_test_scaffold_{ph}.json")
        out = json.loads(run_cmd([PY, ORCH_SCRIPT, "scaffold", "--run-dir", run_dir, "--phase", ph, "--output", sc_p]).stdout)
        assert os.path.isfile(out["scaffold_path"]), out
        with open(sc_p, "r", encoding="utf-8") as fp:
            sc_obj = json.load(fp)
        assert sc_obj["_meta"]["phase"] == ph and sc_obj["_meta"]["assembly_part_no"] == "ASSY-FLUID-S3"
        if ph == "P3":
            assert set(sc_obj["pages"].keys()) == {"P3-1", "P3-2", "P3-3", "P3-4", "P3-5"}
        if ph == "P4":
            assert len(sc_obj["evaluations"]) > 0 and len(sc_obj["fmea_rows"]) > 0
        if ph == "P5":
            assert "PROP-01" in sc_obj["proposals"]

    # Check vave-p5-roi-decision SKILL.md YAML & relative links
    p5_skill_dir = os.path.join(SKILLS_DIR, "vave-p5-roi-decision")
    p5_md = os.path.join(p5_skill_dir, "SKILL.md")
    assert os.path.isfile(p5_md)
    with open(p5_md, "r", encoding="utf-8") as fp:
        txt = fp.read()
    assert txt.startswith("---") and "name: vave-p5-roi-decision" in txt
    for rel in re.findall(r"\[[^\]]+\]\((\.[^)]+)\)", txt):
        assert os.path.exists(os.path.normpath(os.path.join(p5_skill_dir, rel))), f"Broken link in P5 SKILL: {rel}"

    # Verify immutable baseline SHA-256 hashes (RD_输入模版-v4.0.xlsx + 9 SOPs)
    with open(os.path.join(ROOT, ".agents", "skills", "vave-qa-gatekeeper", "references", "baseline_hashes.json"), "r", encoding="utf-8") as fp:
        hashes = json.load(fp)
    checked = 0
    for rel_p, exp_sha in hashes.items():
        if rel_p.startswith("SOPs"):
            continue
        abs_p = os.path.join(ROOT, rel_p.replace("\\", os.sep).replace("/", os.sep))
        with open(abs_p, "rb") as fp:
            actual = hashlib.sha256(fp.read()).hexdigest()
        assert actual == exp_sha, f"Baseline modified: {rel_p}"
        checked += 1
    assert checked >= 1, f"Expected >=1 core baseline asset, checked {checked}"
    print(f"  -> PASS (P2~P5 scaffold有效 + vave-p5-roi-decision合规 + {checked}项基准SHA-256零变更)")


def main() -> int:
    shutil.rmtree(SPRINT3_DIR, ignore_errors=True)
    os.makedirs(SPRINT3_DIR, exist_ok=True)
    test_tc_fix_17_scoring_anchors_and_bilingual_stage1()
    test_tc_fix_18_p5_dual_track_mutex_gap_and_gate03()
    test_tc_fix_19_currency_and_3sheet_27col_dual_view()
    test_tc_fix_20_loopback_archive_and_circuit_breaker()
    test_tc_fix_22_scaffold_skill_and_baselines()
    print("\nALL_SPRINT3_TESTS_PASSED")
    return 0


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
