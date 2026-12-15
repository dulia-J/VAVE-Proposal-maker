# -*- coding: utf-8 -*-
"""
Sprint 1 定向回归与负向对抗验收测试套件 (TC-FIX-01/02/03/04/12/14 + QA-P4-12 + 黄签回填)。
"""

from __future__ import annotations

import hashlib
import json
import os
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
QA_SCRIPT = os.path.join(SKILLS_DIR, "vave-qa-gatekeeper", "scripts", "qa_gate_runner.py")

P4_DIR = os.path.join(SKILLS_DIR, "vave-p4-eval-fmea", "scripts")
if P4_DIR not in sys.path:
    sys.path.insert(0, P4_DIR)
from p4_evaluator_exporter import (  # noqa: E402
    compute_aiag_vda_ap,
    compute_effective_gate_level,
    compute_safety_policy_gate,
)

SPRINT1_DIR = os.path.join(ROOT, "outputs", "audit_trail", "_sprint1_tests")


def run_cmd(cmd: list[str], expect_rc: int | None = 0) -> subprocess.CompletedProcess:
    proc = subprocess.run(cmd, cwd=ROOT, capture_output=True, text=True, encoding="utf-8")
    if expect_rc is not None and proc.returncode != expect_rc:
        raise AssertionError(
            f"Command failed: {' '.join(cmd)}\nExpected rc={expect_rc}, got {proc.returncode}\n"
            f"STDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
        )
    return proc


def _sync_cloned_gates(run_dir: str, run_id: str, phases: tuple[str, ...]) -> None:
    for ph in phases:
        gp = os.path.join(run_dir, ph, "gate_report.json")
        if os.path.isfile(gp):
            with open(gp, "r", encoding="utf-8") as fp:
                gd = json.load(fp)
            gd["run_id"] = run_id
            with open(gp, "w", encoding="utf-8") as fp:
                json.dump(gd, fp, ensure_ascii=False, indent=2)


def _create_sprint1_demo_xlsx(out_xlsx: str) -> None:
    wb = openpyxl.load_workbook(os.path.join(ROOT, "RD_输入模版-v4.0.xlsx"))
    ws_ctx = wb["项目上下文与商业约束卡"]
    ctx_map = {
        "目标主研究对象": "汽车模块化门控支架测试总成 (ASSY-DEMO-MOD-01)",
        "VAVE研究边界层": "L1_FULL",
        "主持部门与主持人岗位": "CE-成本工程 / 主导成本工程师",
        "预估年产量 Q": 120000,
        "剩余生命周期 L": 5,
        "目标单件降本率": 0.08,
        "允许最长静态回收期": 18,
        "强制法规与冻结硬点": "GB15086 / FMVSS 206 碰撞不可降级 / 4×M8车身定位硬点",
        "总成合同/目标总价": None,
        "行业公开依据版本": "无实测与无核价",
    }
    for r in range(1, ws_ctx.max_row + 1):
        k = str(ws_ctx.cell(r, 1).value or "").strip()
        for kp, nv in ctx_map.items():
            if kp in k:
                ws_ctx.cell(r, 2, nv)

    ws_bom = wb["RD-BOM输入表"]
    if ws_bom.max_row >= 7:
        ws_bom.delete_rows(7, ws_bom.max_row - 6)

    bom_rows = [
        [1, "门控测试", "—", "ASSY-DEMO-MOD-01", "模块化测试总成", 1, "总成工序", "", "assembly", None, None, None, None, 12, "", None, "无成本-待估算", "统领总成定位、传导与安全闭锁", "Y", "C-隐蔽不可见", "SPEC:DEMO-R7", None],
        [2, "门控测试", "ASSY-DEMO-MOD-01", "SUB-DEMO-MECH2X-01", "双联机械执行子组件(2处)", 2, "子组件", "", "assembly", None, None, None, None, 4, "", None, "无成本-待估算", "承载主机械定位", "Y", "C-隐蔽不可见", "SPEC:DEMO-R8", None],
        [3, "门控测试", "SUB-DEMO-MECH2X-01", "CMP-DEMO-PIN3X-01", "加强定位销轴(每子组件3件)", 3, "外购BOP", "", "bop_std", 0.05, None, None, None, 0, "无", None, "无成本-待估算", "传递主锁止剪切力", "Y", "C-隐蔽不可见", "SPEC:DEMO-R9", None],
        [3, "门控测试", "SUB-DEMO-MECH2X-01", "CMP-DEMO-BKT-01", "子组件定位支撑架", 1, "自制件", "CRS-DC04", "stamping", 0.18, 1.5, 80.0, 2, 0, "电镀锌", 0.04, "无成本-待估算", "过渡支撑", "N", "C-隐蔽不可见", "SPEC:DEMO-R10", None],
        [2, "门控测试", "ASSY-DEMO-MOD-01", "SUB-DEMO-HSG-01", "防护盖板子组件", 1, "子组件", "", "assembly", None, None, None, None, 0, "", None, "无成本-待估算", "防护防尘并承载标签", "N", "C-隐蔽不可见", "SPEC:DEMO-R11", None],
        [3, "门控测试", "SUB-DEMO-HSG-01", "CMP-DEMO-COVER-01", "注塑防护上盖", 1, "自制件", "PA66-GF30", "injection", 0.16, 2.0, 120.0, 0, 0, "激光蚀刻Logo", 0.05, "无成本-待估算", "IP65防护与激光Logo标识", "N", "C-隐蔽不可见", "SPEC:DEMO-R12", None],
        [3, "门控测试", "SUB-DEMO-HSG-01", "CMP-DEMO-BASE-01", "主固定底座壳体", 1, "自制件", "PA66-GF30", "injection", 0.30, 2.2, 160.0, 0, 0, "无", 0.08, "无成本-待估算", "定位耦合主支架", "Y", "C-隐蔽不可见", "SPEC:DEMO-R13", None],
        [3, "门控测试", "SUB-DEMO-HSG-01", "CMP-DEMO-SEAL-01", "独立EPDM密封圈", 1, "自制件", "EPDM", "molding", 0.02, 2.0, 100.0, 0, 0, "无", 0.02, "无成本-待估算", "防尘水密封", "N", "C-隐蔽不可见", "SPEC:DEMO-R14", None],
        [3, "门控测试", "SUB-DEMO-HSG-01", "BOP-DEMO-SCR-01", "紧固螺钉", 4, "外购BOP", "", "bop_std", 0.01, None, None, None, 0, "无", None, "无成本-待估算", "固定支撑架", "N", "C-隐蔽不可见", "SPEC:DEMO-R15", None],
    ]
    for r_off, row in enumerate(bom_rows):
        r_idx = 7 + r_off
        for c_i, val in enumerate(row, start=1):
            ws_bom.cell(r_idx, c_i, val)
    wb.save(out_xlsx)


def _build_demo_payloads(p1: dict) -> tuple[dict, dict, dict]:
    p2 = {
        "p2a": {
            "functions": [
                {"fn_id": "F-L1", "fn_name": "保障 + 模块化总成定位与碰撞承载", "l2_sub": "L1总成", "why_parent": "GB15086法规", "interface_flow": "连接车身与内部组件", "carrier_part_nos": ["ASSY-DEMO-MOD-01"], "safety_reg_flag": "Y", "test1": "Y", "test2": "Y", "test3": "N", "is_high_level": True, "is_harmful": False, "evidence_source": "INPUT:RD-BOM输入表!R3"},
                {"fn_id": "F1", "fn_name": "锁止并传递 + 主机械碰撞剪切载荷", "l2_sub": "SUB-DEMO-MECH2X-01", "why_parent": "F-L1", "interface_flow": "IF-01主剪切传递", "carrier_part_nos": ["CMP-DEMO-PIN3X-01", "PROC-SUB-DEMO-MECH2X-01", "PROC-ASSY-DEMO-MOD-01-ASSY"], "safety_reg_flag": "Y", "test1": "Y", "test2": "Y", "test3": "N", "evidence_source": "INPUT:RD-BOM输入表!R5"},
                {"fn_id": "F2", "fn_name": "支撑并定位 + 过渡支架与固定底座", "l2_sub": "SUB-DEMO-HSG-01", "why_parent": "F-L1", "interface_flow": "IF-02过渡支撑", "carrier_part_nos": ["CMP-DEMO-BKT-01", "BOP-DEMO-SCR-01", "CMP-DEMO-BASE-01", "PROC-SUB-DEMO-HSG-01"], "safety_reg_flag": "Y", "test1": "N", "test2": "Y", "test3": "N", "evidence_source": "INPUT:RD-BOM输入表!R6,R9"},
                {"fn_id": "F3", "fn_name": "密封并防护 + 水尘入侵隔离", "l2_sub": "SUB-DEMO-HSG-01", "why_parent": "F1", "interface_flow": "IF-03封闭腔体", "carrier_part_nos": ["CMP-DEMO-COVER-01", "CMP-DEMO-SEAL-01"], "safety_reg_flag": "N", "test1": "N", "test2": "Y", "test3": "Y", "evidence_source": "INPUT:RD-BOM输入表!R8,R10"},
                {"fn_id": "F4", "fn_name": "展示 + 隐蔽上盖激光Logo标识", "l2_sub": "SUB-DEMO-HSG-01", "why_parent": "—", "interface_flow": "无", "carrier_part_nos": ["CMP-DEMO-COVER-01"], "safety_reg_flag": "N", "test1": "N", "test2": "N", "test3": "Y", "evidence_source": "INPUT:RD-BOM输入表!R8"},
                {"fn_id": "H1", "fn_name": "引发 + 分体金属支架装配公差卡滞", "l2_sub": "SUB-DEMO-MECH2X-01", "why_parent": "F2", "interface_flow": "伴随IF-02支撑", "carrier_part_nos": ["CMP-DEMO-BKT-01", "BOP-DEMO-SCR-01"], "safety_reg_flag": "N", "test1": "N", "test2": "N", "test3": "Y", "is_harmful": True, "evidence_source": "SOP:SOP-E2#2.1"},
            ],
            "interfaces": [
                {"id": "IF-01", "flow": "MECH2X(F1) -> 车身", "type": "机械力流", "risk": "安全碰撞"},
                {"id": "IF-02", "flow": "BKT(F2) <-> BASE(F2)", "type": "定位耦合流", "risk": "H1公差卡滞"},
            ],
        },
        "p2b": {
            "arbitration_logs": [
                {"pair": "F1 vs F3", "round1_values": [3, 3, 4, 2, 1], "range": 3, "resolution": "R3质法澄清安全碰撞(S=9)权重后收敛为极差<=2"},
            ],
            "experts": [
                {"role": "R1-研发(RD)", "criteria": "SOP-E4#2.1 不可替代度", "upper_triangle": [[0, 3, 4], [0, 0, 3], [0, 0, 0]]},
                {"role": "R2-工艺(ME)", "criteria": "SOP-E4#2.1 装配复杂度", "upper_triangle": [[0, 3, 4], [0, 0, 3], [0, 0, 0]]},
                {"role": "R3-质法(QE)", "criteria": "SOP-E4#2.1 法规S档位", "upper_triangle": [[0, 3, 4], [0, 0, 3], [0, 0, 0]]},
                {"role": "R4-成本(CE)", "criteria": "SOP-E4#2.1 成本替换弹性", "upper_triangle": [[0, 3, 3], [0, 0, 3], [0, 0, 0]]},
                {"role": "R5-市场(Sales)", "criteria": "SOP-E4#2.1 感知价值", "upper_triangle": [[0, 3, 4], [0, 0, 3], [0, 0, 0]]},
            ],
        },
        "p2c": {
            "allocations": [
                {"part_no": "CMP-DEMO-PIN3X-01", "rule": "RULE-1", "weights": {"F1": 1.0}, "basis": "销轴仅服务F1承载"},
                {"part_no": "CMP-DEMO-BKT-01", "rule": "RULE-2", "surface_fn": "F3", "base_weights": {"F2": 1.0}, "basis": "F3=电镀锌; 基体归F2"},
                {"part_no": "CMP-DEMO-COVER-01", "rule": "RULE-2", "surface_fn": "F4", "base_weights": {"F3": 1.0}, "basis": "F4=激光Logo; 壳体归F3"},
                {"part_no": "CMP-DEMO-BASE-01", "rule": "RULE-3", "weights": {"F2": 0.7, "F1": 0.3}, "basis": "底座70%定位+30%传力"},
                {"part_no": "CMP-DEMO-SEAL-01", "rule": "RULE-1", "weights": {"F3": 1.0}, "basis": "密封圈服务F3"},
                {"part_no": "BOP-DEMO-SCR-01", "rule": "RULE-1", "weights": {"F2": 1.0}, "basis": "螺钉服务F2固定"},
                {"part_no": "PROC-SUB-DEMO-MECH2X-01", "rule": "RULE-4", "weights": {"F1": 0.6, "F2": 0.4}, "basis": "子组件装焊占比"},
                {"part_no": "PROC-SUB-DEMO-HSG-01", "rule": "RULE-4", "weights": {"F2": 0.5, "F3": 0.5}, "basis": "护盖密封装配占比"},
                {"part_no": "PROC-ASSY-DEMO-MOD-01-ASSY", "rule": "RULE-4", "weights": {"F1": 0.5, "F2": 0.5}, "basis": "总成合装"},
            ]
        },
        "p2d": {
            "routing": [
                {"fn_id": "F1", "fn_name": "锁止并传递 + 主机械碰撞剪切载荷", "node_class": "① 主基本功能(保护)", "why_parent": "FH", "p3_route": "P3-1/P3-4 仅提良率/工艺效率", "fmea_s_chain": "F1失效 → 碰撞脱落 → S=9"},
                {"fn_id": "F2", "fn_name": "支撑并定位 + 过渡支架与固定底座", "node_class": "② 核心辅功能", "why_parent": "F1", "p3_route": "P3-1/P3-2 裁剪独立BKT与螺钉", "fmea_s_chain": "F2失效 → 定位偏移 → S=8"},
                {"fn_id": "F3", "fn_name": "密封并防护 + 水尘入侵隔离", "node_class": "③ 衍生主攻(LV-A)", "why_parent": "F1", "p3_route": "P3-1/P3-3 密封集成化", "fmea_s_chain": "F3失效 → 进水氧化 → S=7"},
                {"fn_id": "F4", "fn_name": "展示 + 隐蔽上盖激光Logo标识", "node_class": "④ 冗余(ELIM直砍)", "why_parent": "—", "p3_route": "P3-4 ECRS直砍Logo", "fmea_s_chain": "F4失效 → 零后果 → S=1"},
                {"fn_id": "H1", "fn_name": "引发 + 分体金属支架装配公差卡滞", "node_class": "⑤ 有害副作用", "why_parent": "F2", "p3_route": "P3-2 TRIZ组件裁剪", "fmea_s_chain": "高低温卡滞 → S=7"},
            ]
        },
    }

    lines = {x["part_no"]: x for x in p1["lines"]}
    ci_bkt = lines["CMP-DEMO-BKT-01"]["ci_share"]
    ci_scr = lines["BOP-DEMO-SCR-01"]["ci_share"]
    ci_seal = lines["CMP-DEMO-SEAL-01"]["ci_share"]
    fin_cov = lines["CMP-DEMO-COVER-01"]["finish_cost"] / p1["est_index_sum"]
    ci_proc_hsg = lines["PROC-SUB-DEMO-HSG-01"]["ci_share"]
    ci_proc_mech = lines["PROC-SUB-DEMO-MECH2X-01"]["ci_share"]
    ci_proc_assy = lines["PROC-ASSY-DEMO-MOD-01-ASSY"]["ci_share"]

    p3 = {
        "pages": {
            "P3-1": {
                "method_name": "P3-1 第一性原理", "ammo_pack": {"targets": ["F2", "F3", "H1"]},
                "reasoning_matrix": ["模内一体卡爪代替独立金属BKT"],
                "ideas": [
                    {"idea_id": "DEMO-FP-01", "source_method": "P3-1 第一性原理", "optimization_level": "L2跨组件架构级", "target_fn_ids": ["F2", "H1"], "target_part_nos": ["CMP-DEMO-BKT-01", "BOP-DEMO-SCR-01", "CMP-DEMO-BASE-01"], "action_type": "non_load_topology", "description": "在底座模具中集成定位筋槽取消独立支架BKT与螺钉", "estimated_saving_pct": round(ci_bkt + ci_scr, 4), "saving_derivation": "CALC:CI(CMP-DEMO-BKT-01)+CI(BOP-DEMO-SCR-01)", "overlap_cluster_id": "C-BKT", "evidence_source": "SOP:SOP-I1#2", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                    {"idea_id": "DEMO-FP-02", "source_method": "P3-1 第一性原理", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F3"], "target_part_nos": ["CMP-DEMO-SEAL-01", "CMP-DEMO-COVER-01"], "description": "上盖一体注塑唇替代独立密封圈(低分测试自动DROP)", "estimated_saving_pct": round(0.8 * ci_seal, 4), "saving_derivation": "CALC:0.8*CI(CMP-DEMO-SEAL-01)", "overlap_cluster_id": "C-SEAL", "evidence_source": "SOP:SOP-I1#2", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                    {"idea_id": "DEMO-FP-03", "source_method": "P3-1 第一性原理", "optimization_level": "L2跨组件架构级", "target_fn_ids": ["F1"], "target_part_nos": ["PROC-SUB-DEMO-MECH2X-01"], "action_type": "process_efficiency", "description": "PROTECT合规示例：销轴子组件双工位并装夹具提效15%且不改变任何载荷规格", "estimated_saving_pct": round(0.15 * ci_proc_mech, 4), "saving_derivation": "CALC:0.15*CI(PROC-SUB-DEMO-MECH2X-01)", "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I1#2", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                ],
            },
            "P3-2": {
                "method_name": "P3-2 TRIZ矛盾与裁剪", "ammo_pack": {"targets": ["F2", "F3", "H1"]},
                "reasoning_matrix": ["裁剪BKT功能转嫁BASE"],
                "ideas": [
                    {"idea_id": "DEMO-TRIZ-01", "source_method": "P3-2 TRIZ", "optimization_level": "L2跨组件架构级", "target_fn_ids": ["F2", "H1"], "target_part_nos": ["CMP-DEMO-BKT-01", "CMP-DEMO-BASE-01"], "action_type": "non_load_topology", "description": "TRIZ裁剪金属BKT消除装配公差卡滞(H1)", "estimated_saving_pct": round(ci_bkt, 4), "saving_derivation": "CALC:CI(CMP-DEMO-BKT-01)", "overlap_cluster_id": "C-BKT", "evidence_source": "SOP:SOP-I2#2", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                    {"idea_id": "DEMO-TRIZ-02", "source_method": "P3-2 TRIZ", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F3"], "target_part_nos": ["CMP-DEMO-COVER-01", "PROC-SUB-DEMO-HSG-01"], "description": "护盖子组件装配线定位防呆卡扣优化(低于3.50锚定MERGE测试)", "estimated_saving_pct": round(0.2 * ci_proc_hsg, 4), "saving_derivation": "CALC:0.2*CI(PROC-SUB-DEMO-HSG-01)", "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I2#2", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                    {"idea_id": "DEMO-TRIZ-03", "source_method": "P3-2 TRIZ", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F4"], "target_part_nos": ["CMP-DEMO-COVER-01"], "description": "分离外饰与内部功能去除隐蔽饰盖激光刻标", "estimated_saving_pct": round(fin_cov, 4), "saving_derivation": "CALC:FINISH_CI(CMP-DEMO-COVER-01)", "overlap_cluster_id": "C-LOGO", "evidence_source": "SOP:SOP-I2#2", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                ],
            },
            "P3-3": {
                "method_name": "P3-3 竞品拆解对标", "has_physical_teardown_report": False, "ammo_pack": {"targets": ["F3"]},
                "reasoning_matrix": ["无拆解报告对照挂黄签"],
                "ideas": [
                    {"idea_id": "DEMO-BM-01", "source_method": "P3-3 竞品对标", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F3"], "target_part_nos": ["CMP-DEMO-SEAL-01"], "description": "对标行业通用模压密封圈平台采购降本15%", "estimated_saving_pct": round(0.15 * ci_seal, 4), "saving_derivation": "CALC:0.15*CI(CMP-DEMO-SEAL-01)", "overlap_cluster_id": "C-SEAL", "evidence_source": "SOP:SOP-I3#2", "yellow_signs": ["YS_NO_TEARDOWN_TRUTH"]},
                    {"idea_id": "DEMO-BM-02", "source_method": "P3-3 竞品对标", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F2"], "target_part_nos": ["BOP-DEMO-SCR-01"], "action_type": "process_efficiency", "description": "对标标准自攻螺钉集采提效(无主提案锚点MERGE淘汰测试)", "estimated_saving_pct": round(0.2 * ci_scr, 4), "saving_derivation": "CALC:0.2*CI(BOP-DEMO-SCR-01)", "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I3#2", "yellow_signs": ["YS_NO_TEARDOWN_TRUTH"]},
                    {"idea_id": "DEMO-BM-03", "source_method": "P3-3 竞品对标", "optimization_level": "L2跨组件架构级", "target_fn_ids": ["F2"], "target_part_nos": ["CMP-DEMO-BASE-01"], "action_type": "non_load_topology", "description": "对标底座非主载筋格减重排布提节拍", "estimated_saving_pct": round(0.05 * lines["CMP-DEMO-BASE-01"]["ci_share"], 4), "saving_derivation": "CALC:0.05*CI(CMP-DEMO-BASE-01)", "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I3#2", "yellow_signs": ["YS_NO_TEARDOWN_TRUTH"]},
                ],
            },
            "P3-4": {
                "method_name": "P3-4 DFMA与ECRS", "ammo_pack": {"targets": ["F4", "F1"]},
                "reasoning_matrix": ["ECRS取消C区激光Logo"],
                "ideas": [
                    {"idea_id": "DEMO-DFMA-01", "source_method": "P3-4 DFMA+ECRS", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F4"], "target_part_nos": ["CMP-DEMO-COVER-01"], "description": "ECRS取消隐蔽饰盖激光刻标", "estimated_saving_pct": round(fin_cov, 4), "saving_derivation": "CALC:FINISH_CI(CMP-DEMO-COVER-01)", "overlap_cluster_id": "C-LOGO", "evidence_source": "SOP:SOP-I4#2", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                    {"idea_id": "DEMO-DFMA-02", "source_method": "P3-4 DFMA+ECRS", "optimization_level": "L2跨组件架构级", "target_fn_ids": ["F2"], "target_part_nos": ["PROC-ASSY-DEMO-MOD-01-ASSY"], "action_type": "process_efficiency", "description": "ECRS合装夹具并步提效20%", "estimated_saving_pct": round(0.2 * ci_proc_assy, 4), "saving_derivation": "CALC:0.2*CI(PROC-ASSY-DEMO-MOD-01-ASSY)", "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I4#2", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                    {"idea_id": "DEMO-DFMA-03", "source_method": "P3-4 DFMA+ECRS", "optimization_level": "L2跨组件架构级", "target_fn_ids": ["F3"], "target_part_nos": ["PROC-SUB-DEMO-HSG-01"], "description": "简化护盖卡合工序", "estimated_saving_pct": round(0.1 * ci_proc_hsg, 4), "saving_derivation": "CALC:0.1*CI(PROC-SUB-DEMO-HSG-01)", "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I4#2", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                ],
            },
            "P3-5": {
                "method_name": "P3-5 材工切换与平台化", "ammo_pack": {"targets": ["F2", "F3"]},
                "reasoning_matrix": ["BOP与材料平台切换"],
                "ideas": [
                    {"idea_id": "DEMO-MPS-01", "source_method": "P3-5 材工平台", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F3"], "target_part_nos": ["CMP-DEMO-SEAL-01"], "description": "EPDM配方标准化", "estimated_saving_pct": round(0.1 * ci_seal, 4), "saving_derivation": "CALC:0.1*CI(CMP-DEMO-SEAL-01)", "overlap_cluster_id": "C-SEAL", "evidence_source": "SOP:SOP-I5#2", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                    {"idea_id": "DEMO-MPS-02", "source_method": "P3-5 材工平台", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F2"], "target_part_nos": ["CMP-DEMO-BKT-01"], "action_type": "non_load_topology", "description": "非主载支架集成入底座同步省去支架电镀工序", "estimated_saving_pct": round(lines["CMP-DEMO-BKT-01"]["finish_cost"] / p1["est_index_sum"], 4), "saving_derivation": "CALC:FINISH_CI(CMP-DEMO-BKT-01)", "overlap_cluster_id": "C-BKT", "evidence_source": "SOP:SOP-I5#2", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                    {"idea_id": "DEMO-MPS-03", "source_method": "P3-5 材工平台", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F3"], "target_part_nos": ["CMP-DEMO-COVER-01"], "description": "注塑热流道提效率", "estimated_saving_pct": round(0.1 * lines["CMP-DEMO-COVER-01"]["ci_share"], 4), "saving_derivation": "CALC:0.1*CI(CMP-DEMO-COVER-01)", "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I5#2", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                ],
            },
        }
    }

    p4 = {
        "weights": [0.30, 0.25, 0.20, 0.15, 0.10],
        "baseline_summary": "测试基线总成",
        "evaluations": [
            {"idea_id": "DEMO-FP-01", "scores": [4, 4, 4, 4, 5], "final_decision": "YES (→PROP-01)", "proposal_group": "取消独立支架主提案"},
            # TC-FIX-01: User falsely marks YES with score 3.35 (<3.50) -> P4 must auto-exclude (0 暂缓/淘汰 in final)!
            {"idea_id": "DEMO-FP-02", "scores": [3, 3, 4, 3, 4], "final_decision": "YES (→PROP-99)", "proposal_group": "低于3.50却强填YES测试自动拦截淘汰"},
            {"idea_id": "DEMO-FP-03", "scores": [2, 5, 4, 4, 4], "final_decision": "YES (→PROP-02)", "proposal_group": "销轴并装提效主提案"},
            {"idea_id": "DEMO-TRIZ-01", "scores": [4, 4, 4, 4, 5], "final_decision": "MERGE (→PROP-01)", "proposal_group": "TRIZ裁剪并入PROP-01"},
            # TC-FIX-01: Anchored MERGE with score 3.30 -> shortlisted as (协同并入→PROP-01), NOT (暂缓/淘汰)!
            {"idea_id": "DEMO-TRIZ-02", "scores": [2, 4, 4, 3, 4], "final_decision": "MERGE (→PROP-01)", "proposal_group": "护盖防呆卡扣协同并入PROP-01"},
            {"idea_id": "DEMO-TRIZ-03", "scores": [3, 5, 5, 5, 4], "final_decision": "YES (→PROP-03)", "proposal_group": "取消激光Logo主提案"},
            {"idea_id": "DEMO-BM-01", "scores": [2, 4, 4, 4, 4], "final_decision": "DROP (淘汰)", "proposal_group": "密封圈小额优化暂缓"},
            # TC-FIX-01: Unanchored MERGE pointing to non-existent/dropped PROP-98 -> auto-excluded!
            {"idea_id": "DEMO-BM-02", "scores": [2, 4, 4, 3, 4], "final_decision": "MERGE (→PROP-98)", "proposal_group": "无有效主提案锚点测试自动剔除"},
            {"idea_id": "DEMO-BM-03", "scores": [2, 3, 4, 4, 4], "final_decision": "DROP (淘汰)", "proposal_group": "底座筋格微调暂缓"},
            {"idea_id": "DEMO-DFMA-01", "scores": [3, 5, 5, 5, 5], "final_decision": "MERGE (→PROP-03)", "proposal_group": "ECRS取消Logo并入PROP-03"},
            {"idea_id": "DEMO-DFMA-02", "scores": [2, 4, 4, 4, 4], "final_decision": "DROP (淘汰)", "proposal_group": "夹具并步待下期"},
            {"idea_id": "DEMO-DFMA-03", "scores": [2, 4, 4, 4, 4], "final_decision": "DROP (淘汰)", "proposal_group": "卡合微调待下期"},
            {"idea_id": "DEMO-MPS-01", "scores": [2, 4, 4, 4, 4], "final_decision": "DROP (淘汰)", "proposal_group": "配方统采待下期"},
            {"idea_id": "DEMO-MPS-02", "scores": [2, 4, 4, 4, 4], "final_decision": "DROP (淘汰)", "proposal_group": "附随PROP-01暂不单列"},
            {"idea_id": "DEMO-MPS-03", "scores": [2, 4, 4, 4, 4], "final_decision": "DROP (淘汰)", "proposal_group": "热流道改造待下期"},
        ],
        "fmea_rows": [
            {"fmea_id": "FMEA-D1", "fn_id": "F2", "carrier": "CMP-DEMO-BKT-01 / CMP-DEMO-BASE-01", "linked_idea_ids": ["DEMO-FP-01", "DEMO-TRIZ-01"], "failure_mode": "底座一体定位筋蠕变偏位", "failure_cause": "PA66高温蠕变", "S": 8, "O": 2, "D": 3, "current_controls": "三坐标抽检", "vave_risk_req": "须过85℃热老化定位尺寸校验", "related_proposal": "PROP-01", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
            {"fmea_id": "FMEA-D2", "fn_id": "F1", "carrier": "PROC-SUB-DEMO-MECH2X-01 / CMP-DEMO-PIN3X-01", "linked_idea_ids": ["DEMO-FP-03"], "failure_mode": "销轴并装预压不到位", "failure_cause": "双工位夹具行程偏差", "S": 9, "O": 2, "D": 3, "current_controls": "压装压力-位移曲线全检", "vave_risk_req": "保持销轴碰撞载荷且全检压装曲线", "related_proposal": "PROP-02", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
            {"fmea_id": "FMEA-D3", "fn_id": "F3", "carrier": "CMP-DEMO-COVER-01 / PROC-SUB-DEMO-HSG-01", "linked_idea_ids": ["DEMO-TRIZ-02"], "failure_mode": "护盖卡扣配合缝隙偏大", "failure_cause": "卡扣模具磨损", "S": 7, "O": 2, "D": 3, "current_controls": "气密抽检", "vave_risk_req": "满足IP65防护验证", "related_proposal": "PROP-01", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
            {"fmea_id": "FMEA-D4", "fn_id": "F4", "carrier": "CMP-DEMO-COVER-01", "linked_idea_ids": ["DEMO-TRIZ-03", "DEMO-DFMA-01"], "failure_mode": "无激光Logo仅模腔字符辨识", "failure_cause": "模具字符浅", "S": 1, "O": 1, "D": 1, "current_controls": "首件字高检查", "vave_risk_req": "C区仅需模腔日历章追溯", "related_proposal": "PROP-03", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
        ],
    }
    return p2, p3, p4


def test_tc_fix_03_ap_table_and_three_track() -> None:
    print("[TC-FIX-03A] 验证纯 AIAG-VDA 2019 官方 AP 表与三轨解耦 ...")
    cases = [
        (10, 1, 10, "L", "—", "L"),
        (9, 2, 5, "H", "SAFETY-HOLD(企标强控:S>=9&O>=2)", "H"),
        (9, 2, 4, "M", "SAFETY-HOLD(企标强控:S>=9&O>=2)", "H"),
        (9, 2, 3, "M", "SAFETY-HOLD(企标强控:S>=9&O>=2)", "H"),  # RPN=54
        (8, 5, 7, "H", "—", "H"),
        (8, 5, 6, "M", "—", "M"),  # RPN=240>=70 still official M!
        (6, 8, 5, "H", "—", "H"),
        (6, 8, 4, "M", "—", "M"),
        (4, 8, 5, "M", "—", "M"),
        (4, 8, 4, "L", "—", "L"),
    ]
    for s, o, d, exp_ap, exp_spg, exp_eff in cases:
        ap = compute_aiag_vda_ap(s, o, d)
        spg = compute_safety_policy_gate(s, o)
        eff = compute_effective_gate_level(ap, spg)
        assert ap == exp_ap and spg == exp_spg and eff == exp_eff, (
            f"SOD=({s},{o},{d}) expected=({exp_ap},{exp_spg},{exp_eff}), got=({ap},{spg},{eff})"
        )
    print("  -> PASS (10组 AIAG-VDA 2019 官方 AP 查表边界 + 企标 S>=9&O>=2 三轨解耦精确通过)")


def test_sprint1_pipeline_and_adversarials() -> None:
    shutil.rmtree(SPRINT1_DIR, ignore_errors=True)
    os.makedirs(SPRINT1_DIR, exist_ok=True)
    demo_xlsx = os.path.join(SPRINT1_DIR, "demo_3layer_assy.xlsx")
    _create_sprint1_demo_xlsx(demo_xlsx)

    base_run = os.path.join(SPRINT1_DIR, "base_pass")
    base_final = os.path.join(base_run, "final_sandbox")
    run_cmd([PY, ORCH_SCRIPT, "init", "--run-dir", base_run, "--final-dir", base_final, "--input", demo_xlsx])
    run_cmd([PY, P0_SCRIPT, "--input", demo_xlsx, "--run-dir", base_run])
    run_cmd([PY, QA_SCRIPT, "--phase", "P0", "--run-dir", base_run])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", base_run, "--phase", "P0"])

    run_cmd([PY, ORCH_SCRIPT, "check-unlock", "--run-dir", base_run, "--phase", "P1"])
    run_cmd([PY, P1_SCRIPT, "--run-dir", base_run])
    run_cmd([PY, QA_SCRIPT, "--phase", "P1", "--run-dir", base_run])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", base_run, "--phase", "P1"])

    # TC-FIX-04: verify L2(2) x L3(3) cumulative_qty == 6.0 and 6x unit BOP cost
    with open(os.path.join(base_run, "P1", "p1_cost_baseline.json"), "r", encoding="utf-8") as fp:
        p1 = json.load(fp)
    pin_line = next(x for x in p1["lines"] if x["part_no"] == "CMP-DEMO-PIN3X-01")
    bkt_line = next(x for x in p1["lines"] if x["part_no"] == "CMP-DEMO-BKT-01")
    assert pin_line["qty_per_parent"] == 3.0 and pin_line["cumulative_qty"] == 6.0 and pin_line["qty"] == 6.0, pin_line
    assert abs(pin_line["est_index"] - 9.0) < 1e-4, f"PIN(1.50) x 6 应=9.0，实得 {pin_line['est_index']}"
    assert bkt_line["cumulative_qty"] == 2.0, f"BKT 在 qty=2 子组件下应为 2.0，实得 {bkt_line['cumulative_qty']}"
    print("[TC-FIX-04A] PASS (L2=2 × L3=3 -> cumulative_qty=6.0, 成本=1.50×6=9.0)")

    # TC-FIX-04 Negative: tamper P1 qty -> QA-P1-08 FAIL (RC=2)
    tc04_neg = os.path.join(SPRINT1_DIR, "tc04_neg")
    shutil.copytree(base_run, tc04_neg)
    _sync_cloned_gates(tc04_neg, "tc04_neg", ("P0",))
    with open(os.path.join(tc04_neg, "P1", "p1_cost_baseline.json"), "r", encoding="utf-8") as fp:
        p1_tamper = json.load(fp)
    for x in p1_tamper["lines"]:
        if x["part_no"] == "CMP-DEMO-PIN3X-01":
            x["qty"] = 3.0
            x["cumulative_qty"] = 3.0
    with open(os.path.join(tc04_neg, "P1", "p1_cost_baseline.json"), "w", encoding="utf-8") as fp:
        json.dump(p1_tamper, fp, ensure_ascii=False, indent=2)
    run_cmd([PY, QA_SCRIPT, "--phase", "P1", "--run-dir", tc04_neg], expect_rc=2)
    with open(os.path.join(tc04_neg, "P1", "gate_report.json"), "r", encoding="utf-8") as fp:
        assert next(a for a in json.load(fp)["assertions"] if a["id"] == "QA-P1-08")["status"] == "FAIL"
    print("[TC-FIX-04B] PASS (篡改 P1 用量漏乘被 QA-P1-08 精准拦阻 RC=2)")

    p2, p3, p4 = _build_demo_payloads(p1)
    p2_in = os.path.join(base_run, "P2", "_p2_input.json")
    os.makedirs(os.path.dirname(p2_in), exist_ok=True)
    with open(p2_in, "w", encoding="utf-8") as fp:
        json.dump(p2, fp, ensure_ascii=False, indent=2)
    run_cmd([PY, ORCH_SCRIPT, "check-unlock", "--run-dir", base_run, "--phase", "P2"])
    run_cmd([PY, P2_SCRIPT, "--run-dir", base_run, "--p2-input", p2_in])
    run_cmd([PY, QA_SCRIPT, "--phase", "P2", "--run-dir", base_run])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", base_run, "--phase", "P2"])

    p3_in = os.path.join(base_run, "P3", "_p3_input.json")
    os.makedirs(os.path.dirname(p3_in), exist_ok=True)
    with open(p3_in, "w", encoding="utf-8") as fp:
        json.dump(p3, fp, ensure_ascii=False, indent=2)
    run_cmd([PY, ORCH_SCRIPT, "check-unlock", "--run-dir", base_run, "--phase", "P3"])
    run_cmd([PY, P3_SCRIPT, "--run-dir", base_run, "--p3-input", p3_in])
    run_cmd([PY, QA_SCRIPT, "--phase", "P3", "--run-dir", base_run])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", base_run, "--phase", "P3"])

    # TC-FIX-14: CALC arithmetic tampering (inflated, pure-text, exceeds CI cap) -> P3 & QA-P3-07 block!
    for sub_id, mod_fn, expect_tok in [
        ("tc14_inflate", lambda it: it.update({"estimated_saving_pct": 0.50, "saving_derivation": "CALC:0.10*CI(CMP-DEMO-BKT-01)"}), "CALC_MISMATCH"),
        ("tc14_text", lambda it: it.update({"saving_derivation": "CALC:part_count_consolidation"}), "CALC_"),
        ("tc14_overci", lambda it: it.update({"estimated_saving_pct": round(2.0 * bkt_line["ci_share"], 4), "saving_derivation": "CALC:2.0*CI(CMP-DEMO-BKT-01)"}), "CALC_EXCEEDS_PART_CI"),
    ]:
        tdir = os.path.join(SPRINT1_DIR, sub_id)
        shutil.copytree(base_run, tdir)
        _sync_cloned_gates(tdir, sub_id, ("P0", "P1", "P2"))
        p3_bad = json.loads(json.dumps(p3))
        mod_fn(p3_bad["pages"]["P3-1"]["ideas"][0])
        bad_in = os.path.join(tdir, "P3", "_p3_input.json")
        with open(bad_in, "w", encoding="utf-8") as fp:
            json.dump(p3_bad, fp, ensure_ascii=False, indent=2)
        pr = run_cmd([PY, P3_SCRIPT, "--run-dir", tdir, "--p3-input", bad_in], expect_rc=2)
        assert expect_tok in pr.stdout, pr.stdout
        # Also verify QA-P3-07 catches directly tampered P3 pool
        p36_p = os.path.join(tdir, "P3", "p3_6_convergence_pool.json")
        with open(p36_p, "r", encoding="utf-8") as fp:
            p36_bad = json.load(fp)
        mod_fn(p36_bad["ideas"][0])
        with open(p36_p, "w", encoding="utf-8") as fp:
            json.dump(p36_bad, fp, ensure_ascii=False, indent=2)
        run_cmd([PY, QA_SCRIPT, "--phase", "P3", "--run-dir", tdir], expect_rc=2)
        with open(os.path.join(tdir, "P3", "gate_report.json"), "r", encoding="utf-8") as fp:
            assert next(a for a in json.load(fp)["assertions"] if a["id"] == "QA-P3-07")["status"] == "FAIL"
    print("[TC-FIX-14] PASS (虚报 CALC 偏差 / 纯文字算式 / 超零件CI上限 100% 被 P3 与 QA-P3-07 拦截 RC=2)")

    # TC-FIX-12: PROTECT channel lock violation -> P3 & QA-P3-09 block!
    tc12 = os.path.join(SPRINT1_DIR, "tc12_protect")
    shutil.copytree(base_run, tc12)
    _sync_cloned_gates(tc12, "tc12_protect", ("P0", "P1", "P2"))
    p3_prot = json.loads(json.dumps(p3))
    p3_prot["pages"]["P3-1"]["ideas"][2].pop("action_type", None)
    p3_prot["pages"]["P3-1"]["ideas"][2]["description"] = "直接降规减容削弱强度换取降本"
    bad_p3_prot = os.path.join(tc12, "P3", "_p3_input.json")
    with open(bad_p3_prot, "w", encoding="utf-8") as fp:
        json.dump(p3_prot, fp, ensure_ascii=False, indent=2)
    pr12 = run_cmd([PY, P3_SCRIPT, "--run-dir", tc12, "--p3-input", bad_p3_prot], expect_rc=2)
    assert "PROTECT_VIOLATION" in pr12.stdout, pr12.stdout
    with open(os.path.join(tc12, "P3", "p3_6_convergence_pool.json"), "r", encoding="utf-8") as fp:
        p36_p12 = json.load(fp)
    for it in p36_p12["ideas"]:
        if it["idea_id"] == "DEMO-FP-03":
            it.pop("action_type", None)
    with open(os.path.join(tc12, "P3", "p3_6_convergence_pool.json"), "w", encoding="utf-8") as fp:
        json.dump(p36_p12, fp, ensure_ascii=False, indent=2)
    run_cmd([PY, QA_SCRIPT, "--phase", "P3", "--run-dir", tc12], expect_rc=2)
    with open(os.path.join(tc12, "P3", "gate_report.json"), "r", encoding="utf-8") as fp:
        assert next(a for a in json.load(fp)["assertions"] if a["id"] == "QA-P3-09")["status"] == "FAIL"
    print("[TC-FIX-12] PASS (纯 PROTECT 通道未声明合法 action_type 降规优化被 P3 与 QA-P3-09 拦阻 RC=2)")

    # Run P4 on base_pass -> validates TC-FIX-01 (<3.50 YES & unanchored MERGE dropped; anchored 3.30 MERGE -> 协同并入) + QA-P4-12 + yellow_signs backfill
    p4_in = os.path.join(base_run, "P4", "_p4_input.json")
    os.makedirs(os.path.dirname(p4_in), exist_ok=True)
    with open(p4_in, "w", encoding="utf-8") as fp:
        json.dump(p4, fp, ensure_ascii=False, indent=2)
    run_cmd([PY, ORCH_SCRIPT, "check-unlock", "--run-dir", base_run, "--phase", "P4"])
    run_cmd([PY, P4_SCRIPT, "--run-dir", base_run, "--p4-input", p4_in, "--final-dir", base_final, "--date-str", "20261205"])
    run_cmd([PY, QA_SCRIPT, "--phase", "ALL", "--run-dir", base_run, "--final-dir", base_final])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", base_run, "--phase", "P4"])

    with open(os.path.join(base_run, "P4", "final_manifest.json"), "r", encoding="utf-8") as fp:
        man = json.load(fp)
    with open(os.path.join(base_run, "P4", "gate_report.json"), "r", encoding="utf-8") as fp:
        g4 = json.load(fp)
    assert "DEMO-FP-02" in man["excluded_drop_ids"], f"<3.50 强填 YES 未淘汰: {man}"
    assert "DEMO-BM-02" in man["excluded_drop_ids"], f"无主提案锚点 MERGE 未淘汰: {man}"
    wb = openpyxl.load_workbook(man["deliverables"]["xlsx"], data_only=False)
    ws = wb["入围降本提案与风险控制合并表"]
    statuses = [str(ws.cell(r, 12).value or "") for r in range(7, ws.max_row + 1)]
    assert all("暂缓" not in s and "淘汰" not in s for s in statuses), f"终版残留暂缓/淘汰: {statuses}"
    assert any("协同并入→PROP-01" in s for s in statuses), f"锚定低分MERGE未显示协同并入: {statuses}"
    assert g4["yellow_signs"] == man["yellow_signs_active"] and len(g4["yellow_signs"]) > 0, (
        f"P4 gate_report.yellow_signs 回填异常: {g4['yellow_signs']}"
    )

    # TC-FIX-01 Negative: Tamper final .xlsx col 12 with "(暂缓/淘汰)" -> QA-P4-06 FAIL (RC=2)
    tc01_neg = os.path.join(SPRINT1_DIR, "tc01_xlsx_tamper")
    shutil.copytree(base_run, tc01_neg)
    _sync_cloned_gates(tc01_neg, "tc01_xlsx_tamper", ("P0", "P1", "P2", "P3"))
    with open(os.path.join(tc01_neg, "P4", "final_manifest.json"), "r", encoding="utf-8") as fp:
        m_01 = json.load(fp)
    f01 = os.path.join(tc01_neg, "final_sandbox")
    m_01["deliverables"]["xlsx"] = os.path.join(f01, os.path.basename(m_01["deliverables"]["xlsx"]))
    m_01["deliverables"]["md"] = os.path.join(f01, os.path.basename(m_01["deliverables"]["md"]))
    with open(os.path.join(tc01_neg, "P4", "final_manifest.json"), "w", encoding="utf-8") as fp:
        json.dump(m_01, fp, ensure_ascii=False, indent=2)
    wb_01 = openpyxl.load_workbook(m_01["deliverables"]["xlsx"])
    wb_01["入围降本提案与风险控制合并表"].cell(7, 12, "MERGE (→PROP-01) (暂缓/淘汰)")
    wb_01.save(m_01["deliverables"]["xlsx"])
    run_cmd([PY, QA_SCRIPT, "--phase", "P4", "--run-dir", tc01_neg, "--final-dir", f01], expect_rc=2)
    with open(os.path.join(tc01_neg, "P4", "gate_report.json"), "r", encoding="utf-8") as fp:
        assert next(a for a in json.load(fp)["assertions"] if a["id"] == "QA-P4-06")["status"] == "FAIL"

    print("[TC-FIX-01 + yellow_signs] PASS (终版0暂缓/淘汰, <3.50 YES 与孤立 MERGE 自动踢除, 锚定 MERGE 规范展示协同并入, 篡改终版状态被 QA-P4-06 拦截, P4黄签已回填)")

    # TC-FIX-02 Negative: unlinked mismatched FMEA -> P4 blocks (RC=2); tampered FMEA in final -> QA-P4-10 blocks (RC=2)
    tc02 = os.path.join(SPRINT1_DIR, "tc02_fmea_mismatch")
    shutil.copytree(base_run, tc02)
    _sync_cloned_gates(tc02, "tc02_fmea_mismatch", ("P0", "P1", "P2", "P3"))
    p4_bad_fmea = json.loads(json.dumps(p4))
    p4_bad_fmea["fmea_rows"] = [
        {
            "fmea_id": "FMEA-D99", "fn_id": "F4", "carrier": "CMP-DEMO-COVER-01",
            "failure_mode": "Logo浅", "failure_cause": "字浅", "S": 1, "O": 1, "D": 1,
            "current_controls": "首检", "vave_risk_req": "模腔字符",
            "related_proposal": "PROP-01", "yellow_signs": ["YS_NO_CAL_CLOSED"],
        }
    ]
    bad_p4_02 = os.path.join(tc02, "P4", "_p4_input.json")
    with open(bad_p4_02, "w", encoding="utf-8") as fp:
        json.dump(p4_bad_fmea, fp, ensure_ascii=False, indent=2)
    shutil.rmtree(os.path.join(tc02, "final_sandbox"), ignore_errors=True)
    pr02 = run_cmd([PY, P4_SCRIPT, "--run-dir", tc02, "--p4-input", bad_p4_02, "--final-dir", os.path.join(tc02, "final_sandbox")], expect_rc=2)
    assert "FMEA_LINK_MISMATCH" in pr02.stdout, pr02.stdout

    # Also verify QA-P4-10 catches cross-part FMEA mismatch directly on exported deliverables
    tc02_qa = os.path.join(SPRINT1_DIR, "tc02_qa_fmea")
    shutil.copytree(base_run, tc02_qa)
    _sync_cloned_gates(tc02_qa, "tc02_qa_fmea", ("P0", "P1", "P2", "P3"))
    with open(os.path.join(tc02_qa, "P4", "final_manifest.json"), "r", encoding="utf-8") as fp:
        m_qa02 = json.load(fp)
    m_qa02["deliverables"]["xlsx"] = os.path.join(tc02_qa, "final_sandbox", os.path.basename(m_qa02["deliverables"]["xlsx"]))
    m_qa02["deliverables"]["md"] = os.path.join(tc02_qa, "final_sandbox", os.path.basename(m_qa02["deliverables"]["md"]))
    with open(os.path.join(tc02_qa, "P4", "final_manifest.json"), "w", encoding="utf-8") as fp:
        json.dump(m_qa02, fp, ensure_ascii=False, indent=2)
    with open(os.path.join(tc02_qa, "P4", "p4_fmea_baseline.json"), "r", encoding="utf-8") as fp:
        f_qa02 = json.load(fp)
    f_qa02["fmea_rows"][0]["linked_idea_ids"] = []
    f_qa02["fmea_rows"][0]["fn_id"] = "F4"
    f_qa02["fmea_rows"][0]["carrier"] = "UNRELATED-PART-XYZ"
    with open(os.path.join(tc02_qa, "P4", "p4_fmea_baseline.json"), "w", encoding="utf-8") as fp:
        json.dump(f_qa02, fp, ensure_ascii=False, indent=2)
    run_cmd([PY, QA_SCRIPT, "--phase", "P4", "--run-dir", tc02_qa, "--final-dir", os.path.join(tc02_qa, "final_sandbox")], expect_rc=2)
    with open(os.path.join(tc02_qa, "P4", "gate_report.json"), "r", encoding="utf-8") as fp:
        assert next(a for a in json.load(fp)["assertions"] if a["id"] == "QA-P4-10")["status"] == "FAIL"
    print("[TC-FIX-02] PASS (FMEA 跨件错绑在 P4 入口与 QA-P4-10 均被 100% 拦阻 RC=2)")

    # TC-FIX-03B Negative: Why S=9 vs FMEA S=8 -> P4 & QA-P4-04 block (RC=2)!
    tc03 = os.path.join(SPRINT1_DIR, "tc03_s_downgrade")
    shutil.copytree(base_run, tc03)
    _sync_cloned_gates(tc03, "tc03_s_downgrade", ("P0", "P1", "P2", "P3"))
    p4_bad_s = json.loads(json.dumps(p4))
    p4_bad_s["fmea_rows"][1]["S"] = 8  # F1 Why chain has S=9!
    bad_p4_03 = os.path.join(tc03, "P4", "_p4_input.json")
    with open(bad_p4_03, "w", encoding="utf-8") as fp:
        json.dump(p4_bad_s, fp, ensure_ascii=False, indent=2)
    pr03 = run_cmd([PY, P4_SCRIPT, "--run-dir", tc03, "--p4-input", bad_p4_03, "--final-dir", os.path.join(tc03, "final_sandbox")], expect_rc=2)
    assert "FMEA_S_DOWNGRADE" in pr03.stdout, pr03.stdout

    # Also verify QA-P4-04 catches tampered p4_fmea_baseline.json S=8 < Why S=9
    tc03_qa = os.path.join(SPRINT1_DIR, "tc03_qa_s_downgrade")
    shutil.copytree(base_run, tc03_qa)
    _sync_cloned_gates(tc03_qa, "tc03_qa_s_downgrade", ("P0", "P1", "P2", "P3"))
    with open(os.path.join(tc03_qa, "P4", "final_manifest.json"), "r", encoding="utf-8") as fp:
        m_03 = json.load(fp)
    f03 = os.path.join(tc03_qa, "final_sandbox")
    m_03["deliverables"]["xlsx"] = os.path.join(f03, os.path.basename(m_03["deliverables"]["xlsx"]))
    m_03["deliverables"]["md"] = os.path.join(f03, os.path.basename(m_03["deliverables"]["md"]))
    with open(os.path.join(tc03_qa, "P4", "final_manifest.json"), "w", encoding="utf-8") as fp:
        json.dump(m_03, fp, ensure_ascii=False, indent=2)
    with open(os.path.join(tc03_qa, "P4", "p4_fmea_baseline.json"), "r", encoding="utf-8") as fp:
        f_03 = json.load(fp)
    for row in f_03["fmea_rows"]:
        if row["fmea_id"] == "FMEA-D2":
            row["S"] = 8
    with open(os.path.join(tc03_qa, "P4", "p4_fmea_baseline.json"), "w", encoding="utf-8") as fp:
        json.dump(f_03, fp, ensure_ascii=False, indent=2)
    run_cmd([PY, QA_SCRIPT, "--phase", "P4", "--run-dir", tc03_qa, "--final-dir", f03], expect_rc=2)
    with open(os.path.join(tc03_qa, "P4", "gate_report.json"), "r", encoding="utf-8") as fp:
        assert next(a for a in json.load(fp)["assertions"] if a["id"] == "QA-P4-04")["status"] == "FAIL"

    print("[TC-FIX-03B] PASS (Why S=9 却填 FMEA S=8 降级在 P4 与 QA-P4-04 均被 100% 拦阻 RC=2)")

    # QA-P4-12 Negative: Tamper final .md row count -> QA-P4-12 FAIL (RC=2)
    tc12_md = os.path.join(SPRINT1_DIR, "tc_md_tamper")
    shutil.copytree(base_run, tc12_md)
    _sync_cloned_gates(tc12_md, "tc_md_tamper", ("P0", "P1", "P2", "P3"))
    with open(os.path.join(tc12_md, "P4", "final_manifest.json"), "r", encoding="utf-8") as fp:
        m_md = json.load(fp)
    new_final = os.path.join(tc12_md, "final_sandbox")
    m_md["deliverables"]["xlsx"] = os.path.join(new_final, os.path.basename(m_md["deliverables"]["xlsx"]))
    m_md["deliverables"]["md"] = os.path.join(new_final, os.path.basename(m_md["deliverables"]["md"]))
    with open(os.path.join(tc12_md, "P4", "final_manifest.json"), "w", encoding="utf-8") as fp:
        json.dump(m_md, fp, ensure_ascii=False, indent=2)
    with open(m_md["deliverables"]["md"], "r", encoding="utf-8") as fp:
        md_lines = fp.read().splitlines()
    # Drop last table data line
    for i in range(len(md_lines) - 1, -1, -1):
        if md_lines[i].startswith("| `PROP-"):
            del md_lines[i]
            break
    with open(m_md["deliverables"]["md"], "w", encoding="utf-8") as fp:
        fp.write("\n".join(md_lines) + "\n")
    run_cmd([PY, QA_SCRIPT, "--phase", "P4", "--run-dir", tc12_md, "--final-dir", new_final], expect_rc=2)
    with open(os.path.join(tc12_md, "P4", "gate_report.json"), "r", encoding="utf-8") as fp:
        assert next(a for a in json.load(fp)["assertions"] if a["id"] == "QA-P4-12")["status"] == "FAIL"
    print("[QA-P4-12] PASS (终版 .md 提案表行数与 .xlsx 失配被 QA-P4-12 精准拦截 RC=2)")


def test_global_final_outputs_and_immutable_baseline() -> None:
    print("[GLOBAL] 扫描生产终版区零(暂缓/淘汰)与8项不可变基准SHA-256 ...")
    final_dirs = [os.path.join(ROOT, "outputs", "final")]
    het_dir = os.path.join(ROOT, "outputs", "audit_trail", "vave_upgrade_verify", "final_het")
    if os.path.isdir(het_dir):
        final_dirs.append(het_dir)

    checked_files = 0
    for fdir in final_dirs:
        if not os.path.isdir(fdir):
            continue
        for fname in os.listdir(fdir):
            fpath = os.path.join(fdir, fname)
            if fname.endswith(".xlsx"):
                checked_files += 1
                wb = openpyxl.load_workbook(fpath, data_only=False)
                ws = wb["入围降本提案与风险控制合并表"]
                for r in range(7, ws.max_row + 1):
                    st = str(ws.cell(r, 12).value or "")
                    assert "暂缓" not in st and "淘汰" not in st and "REJECT" not in st and "DROP" not in st, (
                        f"{fname} R{r} 终版状态异常: {st}"
                    )
            elif fname.endswith(".md"):
                checked_files += 1
                with open(fpath, "r", encoding="utf-8") as fp:
                    in_tbl = False
                    for ln in fp:
                        if ln.startswith("## 入围降本提案"):
                            in_tbl = True
                            continue
                        if in_tbl:
                            if ln.startswith("## "):
                                break
                            if ln.startswith("| `"):
                                assert "暂缓" not in ln and "淘汰" not in ln, f"{fname} MD 表行含暂缓/淘汰: {ln}"

    with open(os.path.join(ROOT, ".agents", "skills", "vave-qa-gatekeeper", "references", "baseline_hashes.json"), "r", encoding="utf-8") as fp:
        hashes = json.load(fp)
    checked_base = 0
    for rel, exp in hashes.items():
        if rel.startswith("SOPs\\") or rel.startswith("SOPs/"):
            continue
        with open(os.path.join(ROOT, rel.replace("\\", os.sep).replace("/", os.sep)), "rb") as fp:
            act = hashlib.sha256(fp.read()).hexdigest()
        assert act == exp, f"不可改原始基准发生篡改: {rel}"
        checked_base += 1
    print(f"  -> PASS (已扫查 {checked_files} 个终版交付文件零暂缓/淘汰; {checked_base} 项不可变原始基准 SHA-256 100% 零改动)")


def main() -> int:
    test_tc_fix_03_ap_table_and_three_track()
    test_sprint1_pipeline_and_adversarials()
    test_global_final_outputs_and_immutable_baseline()
    print("\nALL SPRINT 1 VERIFICATION CHECKS PASSED!")
    return 0


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
