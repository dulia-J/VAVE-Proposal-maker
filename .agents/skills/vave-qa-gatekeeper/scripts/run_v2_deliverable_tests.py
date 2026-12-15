# -*- coding: utf-8 -*-
"""
V2 终版双Sheet严格人审/溯源分离与 B+C 数据来源核实专项验收测试套件 (V2-T1 ~ V2-T4)。
全部临时运行目录严格隔离在 outputs/audit_trail/_v2_deliverable_tests/ 下，零污染 outputs/final/。
"""

from __future__ import annotations

import copy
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
    os.path.join(SKILLS_DIR, "vave-qa-gatekeeper", "scripts"),
):
    if _d not in sys.path:
        sys.path.insert(0, _d)

from qa_independent_specs import (  # noqa: E402
    SUMMARY_EXPECTED_HEADERS,
    SUMMARY_FORBIDDEN_HEADERS,
    SUMMARY_SHEET_NAME,
    TRACE_SHEET_NAME,
)

V2_TEST_DIR = os.path.join(ROOT, "outputs", "audit_trail", "_v2_deliverable_tests")


def run_cmd(cmd: list[str], expect_rc: int | None = 0) -> subprocess.CompletedProcess:
    proc = subprocess.run(cmd, cwd=ROOT, capture_output=True, text=True, encoding="utf-8")
    if expect_rc is not None and proc.returncode != expect_rc:
        raise AssertionError(
            f"Command failed: {' '.join(cmd)}\nExpected rc={expect_rc}, got {proc.returncode}\n"
            f"STDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
        )
    return proc


def _create_valve_workbook(out_xlsx: str, host_post: str | None = "CE") -> None:
    wb = openpyxl.load_workbook(os.path.join(ROOT, "RD_输入模版-v4.0.xlsx"))
    ws_ctx = wb["项目上下文与商业约束卡"]
    updates = {
        "目标主研究对象": "工业液压伺服控制阀总成 (ASSY-V2-VALVE)",
        "VAVE研究边界层": "L1_FULL",
        "预估年产量 Q": 60000,
        "剩余生命周期 L": 5,
        "目标单件降本率": 0.08,
        "允许最长静态回收期": 18.0,
        "强制法规与冻结硬点": "ISO 4413耐压耐冲击 / 4xM8安装面接口冻结",
        "总成合同/目标总价": 220.0,
    }
    for r in range(1, ws_ctx.max_row + 1):
        k = str(ws_ctx.cell(r, 1).value or "").strip()
        for kp, nv in updates.items():
            if kp in k:
                ws_ctx.cell(r, 2, nv)
    # Remove host_home_post row if testing undeclared, else set explicitly
    for r in range(ws_ctx.max_row, 0, -1):
        if "主持" in str(ws_ctx.cell(r, 1).value or ""):
            if host_post is None:
                ws_ctx.delete_rows(r, 1)
            else:
                ws_ctx.cell(r, 2, host_post)
                host_post = "__DONE__"
    if host_post not in (None, "__DONE__"):
        ws_ctx.cell(ws_ctx.max_row + 1, 1, "主持岗位 (host_home_post)")
        ws_ctx.cell(ws_ctx.max_row, 2, host_post)

    ws_bom = wb["RD-BOM输入表"]
    if ws_bom.max_row >= 7:
        ws_bom.delete_rows(7, ws_bom.max_row - 6)
    rows = [
        [1, "液压总成", "—", "ASSY-V2-VALVE", "工业液压伺服控制阀总成", 1, "总成工序", "", "assembly", None, None, None, None, 0, "", 220.0, "直接报价", "统领液压稳压调节与防漏安全", "Y", "C-隐蔽不可见", "总成", None],
        [2, "执行子总成", "ASSY-V2-VALVE", "SUB-V2-ACT", "电磁比例执行子总成", 1, "子组件", "", "assembly", None, None, None, None, 0, "", None, "无实价-待估算", "电液比例驱动", "Y", "C-隐蔽不可见", "子总成", None],
        [3, "执行子总成", "SUB-V2-ACT", "BOP-V2-COIL", "高频比例电磁铁线圈", 1, "外购BOP", "", "bop_std", 0.38, None, None, None, 0, "无", 82.0, "直接报价", "产生比例电磁推力", "Y", "C-隐蔽不可见", "BOP", None],
        [3, "执行子总成", "SUB-V2-ACT", "CMP-V2-YOKE", "冲压导磁固定轭铁", 1, "自制件", "CRS-DC04", "stamping", 0.90, 2.0, 0.10, 2, 0, "电镀锌", 52.0, "直接报价", "导磁定位支撑", "N", "C-隐蔽不可见", "轭铁", None],
        [2, "阀体子总成", "ASSY-V2-VALVE", "SUB-V2-BODY", "阀体流道与端盖子总成", 1, "子组件", "", "assembly", None, None, None, None, 0, "", None, "无实价-待估算", "承载高压液压流道与密封", "Y", "C-隐蔽不可见", "阀体", None],
        [3, "阀体子总成", "SUB-V2-BODY", "CMP-V2-HSG", "主压铸铝合金阀体", 1, "自制件", "Al-ADC12", "die_casting", 0.55, None, 0.12, None, 0, "无", 48.0, "直接报价", "主高压流道载体", "Y", "C-隐蔽不可见", "主阀体", None],
        [3, "阀体子总成", "SUB-V2-BODY", "CMP-V2-CAP", "注塑防护端盖", 1, "自制件", "PA66-GF30", "injection", 0.25, None, 0.08, None, 0, "激光蚀刻Logo", 15.0, "直接报价", "防尘端盖与C区识别", "N", "C-隐蔽不可见", "端盖", None],
    ]
    for r_off, row in enumerate(rows):
        for c_i, val in enumerate(row, start=1):
            ws_bom.cell(7 + r_off, c_i, val)
    wb.save(out_xlsx)


def _setup_pipeline(case_name: str, host_post: str | None = "CE", bc_mode: str = "ESTIMATED") -> tuple[str, str, dict, dict]:
    run_dir = os.path.join(V2_TEST_DIR, case_name)
    final_dir = os.path.join(run_dir, "final_sandbox")
    if os.path.exists(run_dir):
        shutil.rmtree(run_dir)
    os.makedirs(run_dir, exist_ok=True)
    os.makedirs(final_dir, exist_ok=True)
    in_xlsx = os.path.join(run_dir, f"{case_name}.xlsx")
    _create_valve_workbook(in_xlsx, host_post=host_post)

    run_cmd([PY, ORCH_SCRIPT, "init", "--run-dir", run_dir, "--final-dir", final_dir, "--input", in_xlsx])
    run_cmd([PY, P0_SCRIPT, "--input", in_xlsx, "--run-dir", run_dir])
    run_cmd([PY, QA_SCRIPT, "--phase", "P0", "--run-dir", run_dir])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P0"])
    run_cmd([PY, P1_SCRIPT, "--run-dir", run_dir])
    run_cmd([PY, QA_SCRIPT, "--phase", "P1", "--run-dir", run_dir])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P1"])

    p2_data = {
        "p2a": {
            "functions": [
                {"fn_id": "F-L1", "fn_name": "保障 + 液压稳压控制与防漏安全", "l2_sub": "ASSY-V2-VALVE", "why_parent": "ISO 4413", "interface_flow": "IF-01/02", "carrier_part_nos": ["ASSY-V2-VALVE"], "safety_reg_flag": "Y", "test1": "Y", "test2": "Y", "test3": "N", "is_high_level": True, "is_harmful": False, "evidence_source": "INPUT:RD-BOM输入表!R7"},
                {"fn_id": "F1", "fn_name": "驱动并承载 + 高压流道核心调控", "l2_sub": "SUB-V2-ACT", "why_parent": "F-L1", "interface_flow": "IF-01", "carrier_part_nos": ["BOP-V2-COIL", "CMP-V2-HSG", "PROC-ASSY-V2-VALVE-ASSY-VARIANCE"], "safety_reg_flag": "Y", "test1": "Y", "test2": "Y", "test3": "N", "evidence_source": "INPUT:RD-BOM输入表!R9,R12"},
                {"fn_id": "F2", "fn_name": "支撑并导磁 + 轭铁冲压安装定位", "l2_sub": "SUB-V2-ACT", "why_parent": "F1", "interface_flow": "IF-02", "carrier_part_nos": ["CMP-V2-YOKE"], "safety_reg_flag": "N", "test1": "N", "test2": "Y", "test3": "N", "evidence_source": "INPUT:RD-BOM输入表!R10"},
                {"fn_id": "F3", "fn_name": "防锈与防尘 + 轭铁防腐及C区端盖防护", "l2_sub": "SUB-V2-BODY", "why_parent": "F1", "interface_flow": "IF-02", "carrier_part_nos": ["CMP-V2-YOKE", "CMP-V2-CAP"], "safety_reg_flag": "N", "test1": "N", "test2": "Y", "test3": "Y", "evidence_source": "INPUT:RD-BOM输入表!R10,R13"},
                {"fn_id": "F4", "fn_name": "展示 + C区隐蔽端盖激光Logo标识", "l2_sub": "SUB-V2-BODY", "why_parent": None, "interface_flow": "无", "carrier_part_nos": ["CMP-V2-CAP"], "safety_reg_flag": "N", "test1": "N", "test2": "N", "test3": "Y", "evidence_source": "INPUT:RD-BOM输入表!R13"},
            ],
            "interfaces": [{"id": "IF-01", "flow": "COIL->HSG", "type": "电磁-液压", "risk": "泄漏"}, {"id": "IF-02", "flow": "YOKE<->CAP", "type": "支撑防护", "risk": "防腐冗余"}],
        },
        "p2b": {
            "arbitration_logs": [],
            "experts": [
                {"role": "R1-研发(RD)", "criteria": "不可替代性", "round1_upper_triangle": [[0, 4, 3], [0, 0, 1], [0, 0, 0]], "upper_triangle": [[0, 4, 3], [0, 0, 1], [0, 0, 0]]},
                {"role": "R2-工艺(ME)", "criteria": "制造与防错", "round1_upper_triangle": [[0, 4, 3], [0, 0, 1], [0, 0, 0]], "upper_triangle": [[0, 4, 3], [0, 0, 1], [0, 0, 0]]},
                {"role": "R3-成本(CE)", "criteria": "降本潜力", "round1_upper_triangle": [[0, 4, 3], [0, 0, 1], [0, 0, 0]], "upper_triangle": [[0, 4, 3], [0, 0, 1], [0, 0, 0]]},
            ],
        },
        "p2c": {
            "function_worth": {
                "F1": {"worth_share": 0.72, "worth_basis": "BOP线圈+压铸阀体核心"},
                "F2": {"worth_share": 0.08, "worth_basis": "导磁轭铁合理冲压结构"},
                "F3": {"worth_share": 0.20, "worth_basis": "基础防护"},
                "F4": {"worth_share": 0.0, "worth_basis": "C区隐蔽Logo无价值"},
            },
            "allocations": [
                {"part_no": "BOP-V2-COIL", "rule": "RULE-1", "weights": {"F1": 1.0}, "basis": "专用电磁线圈"},
                {"part_no": "CMP-V2-HSG", "rule": "RULE-1", "weights": {"F1": 1.0}, "basis": "高压主阀体"},
                {"part_no": "PROC-ASSY-V2-VALVE-ASSY-VARIANCE", "rule": "RULE-1", "weights": {"F1": 1.0}, "basis": "总成装配差额"},
                {"part_no": "CMP-V2-YOKE", "rule": "RULE-3", "weights": {"F2": 0.85, "F3": 0.15}, "basis": "打包报价未拆表面处理CBD，按冲压主体85%+表面防腐工时15%估算", "has_cad_volume_proof": False},
                {"part_no": "CMP-V2-CAP", "rule": "RULE-3", "weights": {"F3": 0.75, "F4": 0.25}, "basis": "防尘主体75%+隐蔽Logo工艺工时25%", "has_cad_volume_proof": False},
            ],
        },
        "p2d": {
            "routing": [
                {"fn_id": "F1", "fn_name": "驱动并承载", "node_class": "① 主基本功能", "why_parent": "F-L1", "p3_route": "P3-5", "fmea_s_chain": "Why: 阀体/线圈失效致液压泄压 S=9"},
                {"fn_id": "F2", "fn_name": "支撑并导磁", "node_class": "② 辅助功能", "why_parent": "F1", "p3_route": "P3-1 / P3-3", "fmea_s_chain": "Why: 轭铁支撑弱致抖动 S=6"},
                {"fn_id": "F3", "fn_name": "防锈与防尘", "node_class": "② 辅助功能", "why_parent": "F1", "p3_route": "P3-3 / P3-5", "fmea_s_chain": "Why: 防腐不良致锈蚀卡滞 S=7"},
                {"fn_id": "F4", "fn_name": "展示隐蔽Logo", "node_class": "③ 可消除功能", "why_parent": None, "p3_route": "P3-4 ECRS-E", "fmea_s_chain": "Why: 删除C区隐蔽Logo无任何功能衰减 S=2"},
            ],
        },
    }
    p2_in = os.path.join(run_dir, "P2", "_p2_input.json")
    with open(p2_in, "w", encoding="utf-8") as fp:
        json.dump(p2_data, fp, ensure_ascii=False, indent=2)
    run_cmd([PY, P2_SCRIPT, "--run-dir", run_dir, "--p2-input", p2_in])
    run_cmd([PY, QA_SCRIPT, "--phase", "P2", "--run-dir", run_dir])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P2"])

    if bc_mode == "QUOTED":
        bc_g1, bc_s1 = "QUOTED_VENDOR", "QUOTE:RFQ-2026-088 (供应商华锐模具正式报价单，含开模及验证费用)"
        b1, c1 = 25000.0, 15000.0
        bc_g2, bc_s2 = "ZERO_INVESTMENT", "无新增工装与模具费用，随常规切换导入"
        b2, c2 = 0.0, 0.0
    else:
        bc_g1, bc_s1 = "ESTIMATED_ENGINEERING", "基于同类冲压连续模及盐雾DV试验工程经验估算"
        b1, c1 = 35000.0, 20000.0
        bc_g2, bc_s2 = "ZERO_INVESTMENT", "取消端盖激光打标工序，无需新增工装或试验投资"
        b2, c2 = 0.0, 0.0

    p3_data = {
        "pages": {
            "P3-1": {
                "status": "ACTIVE",
                "ammo_pack": {"targets": ["F2", "F3"]},
                "reasoning_matrix": [
                    {"reasoning_id": "FP-V2-01", "target_fn_id": "F2", "governing_physics_equation": "sigma_b = M/W >= 180MPa", "challenged_legacy_assumption": "过保守料厚2.0mm可借由高强冷轧板+局部加强筋拓扑减薄至1.5mm", "theoretical_minimum_limit": "净重由0.90kg降至0.68kg，支撑强度维持等效"}
                ],
                "ideas": [
                    {
                        "idea_id": "V2-FP-01", "source_method": "P3-1 第一性原理", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F2"], "target_part_nos": ["CMP-V2-YOKE"], "source_p2_channel": "LV-A",
                        "fast_route_ref": "F2 -> P3-1", "derived_from_reasoning_id": "FP-V2-01",
                        "bom_feature_anchor": "process=stamping; material=CRS-DC04; hole_count=2; finish=电镀锌",
                        "offsetting_cost_risk": "需高强钢局部成形冲头调整及720h盐雾验证",
                        "tooling_b_cny": b1, "validation_c_cny": c1, "bc_cost_grade": bc_g1, "bc_cost_source": bc_s1,
                        "lead_time_months": 3.0, "currency": "CNY",
                        "description": "导磁轭铁由2.0mm减薄至1.5mm并设局部冲压加强筋同时改用达克罗薄涂层",
                        "estimated_saving_pct": 0.0945, "saving_derivation": "CALC:0.40*CI(CMP-V2-YOKE)",
                        "overlap_cluster_id": "STANDALONE", "evidence_source": "INPUT:RD-BOM输入表!R10",
                    }
                ],
            },
            "P3-2": {
                "status": "WAIVED",
                "waiver_reason": "APPLICABILITY_WAIVER: F4已交由P3-4直接ECRS消除，其余高压件F1采用P3-5材料优选优化",
                "checked_against_fast_nodes": ["F1", "F2", "F3", "F4"],
                "ideas": [],
            },
            "P3-3": {
                "status": "WAIVED",
                "waiver_reason": "APPLICABILITY_WAIVER: 本项目聚焦内部工艺与ECRS减重，无外购件实件拆解对标输入",
                "checked_against_fast_nodes": ["F1", "F2", "F3", "F4"],
                "ideas": [],
            },
            "P3-4": {
                "status": "ACTIVE",
                "ammo_pack": {"targets": ["F4"]},
                "reasoning_matrix": [{"reasoning_id": "ECRS-V2-01", "scan_part_no": "CMP-V2-CAP", "q1_motion": "N", "q2_diff_material": "N", "q3_service": "N", "q4_reg_boundary": "N", "ecrs_action": "E", "rationale": "C区隐蔽端盖激光打标无客户可见度且不涉法规安全"}],
                "ideas": [
                    {
                        "idea_id": "V2-ECRS-01", "source_method": "P3-4 DFMA/ECRS", "optimization_level": "Ln底层单件级",
                        "target_fn_ids": ["F4"], "target_part_nos": ["CMP-V2-CAP"], "source_p2_channel": "ELIM",
                        "fast_route_ref": "F4 -> P3-4", "derived_from_reasoning_id": "ECRS-V2-01",
                        "bom_feature_anchor": "process=injection; finish=激光蚀刻Logo; visibility=C",
                        "offsetting_cost_risk": "仅改模具外购件入库检验点位识别方式（零增本）",
                        "tooling_b_cny": b2, "validation_c_cny": c2, "bc_cost_grade": bc_g2, "bc_cost_source": bc_s2,
                        "lead_time_months": 1.0, "currency": "CNY",
                        "description": "取消C区隐蔽注塑防护端盖表面激光蚀刻Logo工序",
                        "estimated_saving_pct": 0.03, "saving_derivation": "CALC:0.44*CI(CMP-V2-CAP)",
                        "overlap_cluster_id": "STANDALONE", "evidence_source": "INPUT:RD-BOM输入表!R13",
                    }
                ],
            },
            "P3-5": {
                "status": "ACTIVE",
                "ammo_pack": {"targets": ["F2", "F3"]},
                "reasoning_matrix": [{"reasoning_id": "MP-V2-01", "current_spec": "Al-ADC12壁厚均匀化", "candidate_spec": "压铸阀体非承压区浇道减废与模穴排布优化(一模两穴)", "dict_rate_delta": 0.0, "boundary_limits": "仅限非高压油道外侧壁", "mandatory_dv_pv_gate": "10万次脉动耐压台架+氦检漏"}],
                "ideas": [
                    {
                        "idea_id": "V2-MP-01", "source_method": "P3-5 材料/工艺/BOP", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F1"], "target_part_nos": ["CMP-V2-HSG"], "source_p2_channel": "LV-B",
                        "fast_route_ref": "F1 -> P3-5", "derived_from_reasoning_id": "MP-V2-01",
                        "bom_feature_anchor": "process=die_casting; material=Al-ADC12; non_load_topology=yield_nesting",
                        "offsetting_cost_risk": "需氦检漏产线节拍复核(0额外B+C)",
                        "tooling_b_cny": 0.0, "validation_c_cny": 0.0, "bc_cost_grade": "ZERO_INVESTMENT", "bc_cost_source": "利用现有压铸模具型腔浇口修整及一模多穴排版工艺优化",
                        "lead_time_months": 2.0, "currency": "CNY",
                        "description": "压铸阀体非承压外凸缘工艺排布 yield_nesting 优化降废料损耗",
                        "estimated_saving_pct": 0.02, "saving_derivation": "CALC:0.092*CI(CMP-V2-HSG)",
                        "overlap_cluster_id": "MUTEX-SINGLE-ONLY", "evidence_source": "INPUT:RD-BOM输入表!R12",
                    }
                ],
            },
        }
    }
    p3_in = os.path.join(run_dir, "P3", "_p3_input.json")
    with open(p3_in, "w", encoding="utf-8") as fp:
        json.dump(p3_data, fp, ensure_ascii=False, indent=2)
    run_cmd([PY, P3_SCRIPT, "--run-dir", run_dir, "--p3-input", p3_in])
    run_cmd([PY, QA_SCRIPT, "--phase", "P3", "--run-dir", run_dir])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P3"])

    p4_data = {
        "weights": [0.30, 0.25, 0.20, 0.15, 0.10],
        "fx_usd_cny": 6.7695,
        "baseline_summary": "现行工业液压伺服阀标准设计",
        "proposal_packages": {
            "PROP-01": {
                "core_content": "导磁轭铁冲压筋减薄(2.0→1.5mm)并切换环保钝化薄层",
                "risk_and_validation": "720h中性盐雾+10万次振动台架DV/PV验证",
                "offsetting_summary": "冲头修模与试验一次性投入，无新增单件辅材",
            },
            "PROP-02": {
                "core_content": "取消C区隐蔽注塑端盖非可见表面激光Logo工序",
                "risk_and_validation": "产线批次扫码追溯替换验证",
                "offsetting_summary": "零增本（取消独立打标节拍）",
            },
            "PROP-03": {
                "core_content": "压铸主阀体非承压流道模穴排布降浇口废料优化",
                "risk_and_validation": "10万次脉动耐压台架+100%氦检漏下线校验",
                "offsetting_summary": "仅复核下线氦检漏节拍，零额外B+C投资",
            },
        },
        "evaluations": [
            {"idea_id": "V2-FP-01", "scores": [4, 4, 5, 4, 4], "final_decision": "YES (→PROP-01)", "proposal_group": "PROP-01 轭铁结构与涂层优化"},
            {"idea_id": "V2-ECRS-01", "scores": [3, 5, 5, 5, 5], "final_decision": "YES (→PROP-02)", "proposal_group": "PROP-02 取消C区隐蔽Logo"},
            {"idea_id": "V2-MP-01", "scores": [3, 3, 5, 4, 4], "final_decision": "YES (→PROP-03)", "proposal_group": "PROP-03 阀体非承压压铸排布优化", "mutex_group": "MUTEX-SINGLE-ONLY"},
        ],
        "fmea_rows": [
            {
                "fmea_id": "FM-V2-01", "fn_id": "F2/F3", "carrier": "CMP-V2-YOKE", "linked_idea_ids": ["V2-FP-01"],
                "failure_mode": "高强板局部微裂及盐雾防腐失效", "why_chain": "Why: 轭铁支撑弱致抖动 S=7", "failure_cause": "减薄后冲压弯曲圆角应力集中",
                "S": 7, "O": 3, "D": 4, "current_controls": "现行盐雾SOP", "vave_risk_req": "PROP-01须完成720h盐雾及振动台架验证", "related_proposal": "PROP-01", "yellow_signs": ["YS_NO_TEST_TRUTH"],
            },
            {
                "fmea_id": "FM-V2-02", "fn_id": "F4", "carrier": "CMP-V2-CAP", "linked_idea_ids": ["V2-ECRS-01"],
                "failure_mode": "入库批号追溯识别变更", "why_chain": "Why: 删除C区隐蔽Logo无任何功能衰减 S=2", "failure_cause": "取消表面激光打标",
                "S": 2, "O": 1, "D": 2, "current_controls": "包装箱条码", "vave_risk_req": "PROP-02产线外箱条码防错确认", "related_proposal": "PROP-02", "yellow_signs": ["YS_NO_TEST_TRUTH"],
            },
            {
                "fmea_id": "FM-V2-03", "fn_id": "F1", "carrier": "CMP-V2-HSG", "linked_idea_ids": ["V2-MP-01"],
                "failure_mode": "压铸气孔微渗漏风险", "why_chain": "Why: 阀体/线圈失效致液压泄压 S=9", "failure_cause": "改流道排布改变充型热平衡",
                "S": 9, "O": 2, "D": 3, "current_controls": "100%氦检漏", "vave_risk_req": "PROP-03须通过10万次脉动耐压+100%氦检漏", "related_proposal": "PROP-03", "yellow_signs": ["YS_NO_TEST_TRUTH"],
            },
        ],
    }
    return run_dir, final_dir, p3_data, p4_data


def test_v2_t1_t3_deliverables_and_p5_sync() -> None:
    print("[V2-T1 & V2-T3] 人审页12列纯洁性 / 29列溯源关联 / P5终版权威回写消除 P4_PREVIEW_PENDING_P5 ...")
    run_dir, final_dir, _, p4_data = _setup_pipeline("t1_human_review", host_post="CE", bc_mode="ESTIMATED")
    p4_in = os.path.join(run_dir, "P4", "_p4_input.json")
    with open(p4_in, "w", encoding="utf-8") as fp:
        json.dump(p4_data, fp, ensure_ascii=False, indent=2)

    run_cmd([PY, P4_SCRIPT, "--run-dir", run_dir, "--p4-input", p4_in, "--final-dir", final_dir])
    run_cmd([PY, QA_SCRIPT, "--phase", "P4", "--run-dir", run_dir, "--final-dir", final_dir])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P4"])

    with open(os.path.join(run_dir, "P4", "final_manifest.json"), "r", encoding="utf-8") as fp:
        man = json.load(fp)
    xlsx_p = man["deliverables"]["xlsx"]
    md_p = man["deliverables"]["md"]
    with open(md_p, "r", encoding="utf-8") as fp:
        assert "待完成终版决策同步" in fp.read()

    # Run P5 -> must authoritatively sync outputs/final/ and pass QA-P5-06
    run_cmd([PY, P5_SCRIPT, "--run-dir", run_dir])
    run_cmd([PY, QA_SCRIPT, "--phase", "ALL", "--run-dir", run_dir, "--final-dir", final_dir])

    wb = openpyxl.load_workbook(xlsx_p, data_only=False)
    assert wb.sheetnames == [SUMMARY_SHEET_NAME, TRACE_SHEET_NAME], wb.sheetnames
    ws1 = wb[SUMMARY_SHEET_NAME]
    ws2 = wb[TRACE_SHEET_NAME]
    assert ws1.max_column == 12
    assert [ws1.cell(6, c).value for c in range(1, 13)] == SUMMARY_EXPECTED_HEADERS
    assert (ws1.row_dimensions[6].height or 0) >= 28
    assert ws2.max_column == 29

    s1_codes = []
    for r in range(7, ws1.max_row + 1):
        code = str(ws1.cell(r, 1).value or "").strip()
        if not code:
            continue
        s1_codes.append(code)
        assert str(ws1.cell(r, 2).value or "").strip() != ""
        assert str(ws1.cell(r, 3).value or "").strip() != ""
        assert not str(ws1.cell(r, 11).value or "").strip(), "专家评审意见应默认留空"
        rem = str(ws1.cell(r, 12).value or "").strip()
        assert rem != ""
        if code == "PROP-01":
            assert "【预估数据-待核价】" in rem
        else:
            assert "【零新增投入】" in rem
        for forb in SUMMARY_FORBIDDEN_HEADERS:
            for c_i in range(1, 13):
                assert forb not in str(ws1.cell(6, c_i).value or "")
        for c_i in range(1, 13):
            if c_i != 11:
                assert not re.search(r"\b(?:REJECT|DROP|HOLD_BACKUP|BASELINE)\b", str(ws1.cell(r, c_i).value or ""))
    assert len(s1_codes) == 3

    s2_codes = {str(ws2.cell(r, 1).value or "").strip() for r in range(7, ws2.max_row + 1) if ws2.cell(r, 1).value and not str(ws2.cell(r, 1).value).startswith("§C")}
    assert set(s1_codes) <= s2_codes

    # Singleton MUTEX-SINGLE-ONLY must be cleaned up on PROP-03
    with open(os.path.join(run_dir, "P5", "p5_roi_decision.json"), "r", encoding="utf-8") as fp:
        p5 = json.load(fp)
    prop3 = [p for p in p5["proposals"] if p["proposal_code"] == "PROP-03"][0]
    assert prop3["mutex_group"] == "", f"Singleton MUTEX not cleaned up: {prop3}"
    assert p5["synced_final_deliverables"]["p5_synced"] is True

    with open(md_p, "r", encoding="utf-8") as fp:
        md_txt = fp.read()
    assert "P4_PREVIEW_PENDING_P5" not in md_txt
    assert "待完成终版决策同步" not in md_txt
    assert "有条件通过" in md_txt
    print("  -> PASS (2-Sheet 12+29列、空白专家评审意见、备注披露、P5同步及单元素MUTEX清理全部PASS)")


def test_v2_t2_quoted_bc_and_invalid_quote_block() -> None:
    print("[V2-T2] 校验 B+C 正式报价正则拦截与【正式报价】/【零新增投入】免除预估黄签 ...")
    run_dir, final_dir, p3_data, p4_data = _setup_pipeline("t2_quoted_bc", host_post="CE", bc_mode="QUOTED")

    # Negative check: vague QUOTED_VENDOR must fail validate-input
    bad_p3 = copy.deepcopy(p3_data)
    bad_p3["pages"]["P3-1"]["ideas"][0]["bc_cost_source"] = "大概3万元经验估计"
    bad_p3_p = os.path.join(run_dir, "P3", "_bad_quote_p3.json")
    with open(bad_p3_p, "w", encoding="utf-8") as fp:
        json.dump(bad_p3, fp, ensure_ascii=False, indent=2)
    res_bad = run_cmd([PY, ORCH_SCRIPT, "validate-input", "--phase", "P3", "--input", bad_p3_p, "--run-dir", run_dir], expect_rc=2)
    assert "bc_cost_source" in (res_bad.stdout + res_bad.stderr)

    # Positive check: valid RFQ quote -> no YS_ESTIMATED_BC_INVESTMENT & 【正式报价】 in Sheet 1
    p4_in = os.path.join(run_dir, "P4", "_p4_input.json")
    with open(p4_in, "w", encoding="utf-8") as fp:
        json.dump(p4_data, fp, ensure_ascii=False, indent=2)
    run_cmd([PY, P4_SCRIPT, "--run-dir", run_dir, "--p4-input", p4_in, "--final-dir", final_dir])
    run_cmd([PY, QA_SCRIPT, "--phase", "P4", "--run-dir", run_dir, "--final-dir", final_dir])
    run_cmd([PY, P5_SCRIPT, "--run-dir", run_dir])
    run_cmd([PY, QA_SCRIPT, "--phase", "ALL", "--run-dir", run_dir, "--final-dir", final_dir])

    with open(os.path.join(run_dir, "P5", "p5_roi_decision.json"), "r", encoding="utf-8") as fp:
        p5 = json.load(fp)
    assert "YS_ESTIMATED_BC_INVESTMENT" not in p5["yellow_signs_active"]
    wb = openpyxl.load_workbook(p5["synced_final_deliverables"]["xlsx"], data_only=False)
    ws1 = wb[SUMMARY_SHEET_NAME]
    rem_c7 = str(ws1.cell(7, 12).value)
    assert ("【供应商/试验室正式报价】" in rem_c7) or ("【正式报价】" in rem_c7), rem_c7
    print("  -> PASS (B+C 正式报价正则防伪 + 【正式报价】备注披露与黄签精确控制)")


def test_v2_t4_undeclared_host_dangling_ref_and_retry_dedupe() -> None:
    print("[V2-T4] 校验未声明主持岗位黄签、悬空PROP引用阻断与QA自动记次防重 ...")
    run_dir, final_dir, p3_data, p4_data = _setup_pipeline("t4_guards", host_post=None, bc_mode="ESTIMATED")

    # 1. Check undeclared host_home_post emitted YS_UNDECLARED_HOST_POST + CHK-06 WARN
    with open(os.path.join(run_dir, "P0", "p0_inspection.json"), "r", encoding="utf-8") as fp:
        p0 = json.load(fp)
    assert "YS_UNDECLARED_HOST_POST" in p0["yellow_signs"]
    chk06 = [c for c in p0["checks"] if c["check_id"] == "CHK-06"][0]
    assert chk06["status"] == "WARN"

    # 2. Check DANGLING_DROPPED_PROP_REF blocks when FM mentions auto-dropped PROP-02
    bad_p4 = copy.deepcopy(p4_data)
    bad_p4["evaluations"][1]["scores"] = [3, 3, 4, 4, 1]  # <3.50 (3*0.3+3*0.25+4*0.20+4*0.15+1*0.1=3.15) -> auto DROP PROP-02
    bad_p4["fmea_rows"][0]["vave_risk_req"] = "协同PROP-02一起验证"
    bad_p4_in = os.path.join(run_dir, "P4", "_bad_dangling_p4.json")
    with open(bad_p4_in, "w", encoding="utf-8") as fp:
        json.dump(bad_p4, fp, ensure_ascii=False, indent=2)
    proc_dang = run_cmd([PY, P4_SCRIPT, "--run-dir", run_dir, "--p4-input", bad_p4_in, "--final-dir", final_dir], expect_rc=None)
    assert proc_dang.returncode != 0
    assert "DANGLING_DROPPED_PROP_REF" in (proc_dang.stdout + proc_dang.stderr)

    # 3. Check qa_gate_runner FAIL auto-syncs retry_counts without double-counting in record-gate
    with open(os.path.join(run_dir, "pipeline_state.json"), "r", encoding="utf-8") as fp:
        st_before = json.load(fp)
    before_p3_cnt = int(st_before["retry_counts"]["P3"])

    # Corrupt P3 artifact temporarily so QA-P3 FAILs
    p36_p = os.path.join(run_dir, "P3", "p3_6_convergence_pool.json")
    orig_p36 = open(p36_p, "r", encoding="utf-8").read()
    bad_p36_obj = json.loads(orig_p36)
    bad_p36_obj["ideas"][0]["estimated_saving_pct"] = 0.99
    with open(p36_p, "w", encoding="utf-8") as fp:
        json.dump(bad_p36_obj, fp, ensure_ascii=False, indent=2)
    run_cmd([PY, QA_SCRIPT, "--phase", "P3", "--run-dir", run_dir], expect_rc=2)
    with open(os.path.join(run_dir, "pipeline_state.json"), "r", encoding="utf-8") as fp:
        st_after_qa = json.load(fp)
    assert st_after_qa["retry_counts"]["P3"] == before_p3_cnt + 1

    # Calling record-gate immediately for same gate_report checked_at must NOT double increment
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P3"], expect_rc=2)
    with open(os.path.join(run_dir, "pipeline_state.json"), "r", encoding="utf-8") as fp:
        st_after_rec = json.load(fp)
    assert st_after_rec["retry_counts"]["P3"] == before_p3_cnt + 1
    print("  -> PASS (YS_UNDECLARED_HOST_POST + DANGLING_DROPPED_PROP_REF + retry_counts自动记次与防重全通)")


def main() -> int:
    os.makedirs(V2_TEST_DIR, exist_ok=True)
    test_v2_t1_t3_deliverables_and_p5_sync()
    test_v2_t2_quoted_bc_and_invalid_quote_block()
    test_v2_t4_undeclared_host_dangling_ref_and_retry_dedupe()
    print("\nALL V2 DELIVERABLE & GUARDRAIL TESTS PASSED!")
    return 0


if __name__ == "__main__":
    sys.exit(main())
