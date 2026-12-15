# -*- coding: utf-8 -*-
"""
Sprint 2 定向回归与负向对抗验收测试套件 (TC-FIX-05 ~ TC-FIX-16 + 8项不可变基准 SHA-256 校验)。
全部临时运行目录严格隔离在 outputs/audit_trail/_sprint2_tests/ 下，零修改历史脚本、零污染 outputs/final/。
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

ORCH_SCRIPT = os.path.join(SKILLS_DIR, "vave-orchestrator", "scripts", "pipeline_state.py")
P0_SCRIPT = os.path.join(SKILLS_DIR, "vave-p0-p1-intake-cost", "scripts", "p0_input_validator.py")
P1_SCRIPT = os.path.join(SKILLS_DIR, "vave-p0-p1-intake-cost", "scripts", "p1_cost_engine.py")
P2_SCRIPT = os.path.join(SKILLS_DIR, "vave-p2-function-fast", "scripts", "p2_value_math.py")
P3_SCRIPT = os.path.join(SKILLS_DIR, "vave-p3-innovation", "scripts", "p3_pool_aggregator.py")
QA_SCRIPT = os.path.join(SKILLS_DIR, "vave-qa-gatekeeper", "scripts", "qa_gate_runner.py")

P3_DIR = os.path.join(SKILLS_DIR, "vave-p3-innovation", "scripts")
if P3_DIR not in sys.path:
    sys.path.insert(0, P3_DIR)
from p3_pool_aggregator import compute_multiplicative_part_savings  # noqa: E402

SPRINT2_DIR = os.path.join(ROOT, "outputs", "audit_trail", "_sprint2_tests")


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


def _write_workbook(
    out_xlsx: str,
    ctx_updates: dict,
    bom_rows: list[list],
    extra_cols: list[str] | None = None,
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
    if extra_cols:
        base_col = ws_bom.max_column + 1
        for offset, cname in enumerate(extra_cols):
            ws_bom.cell(4, base_col + offset, cname)
            ws_bom.cell(5, base_col + offset, cname)
            ws_bom.cell(6, base_col + offset, "[选填]")

    for r_off, row in enumerate(bom_rows):
        r_idx = 7 + r_off
        for c_i, val in enumerate(row, start=1):
            ws_bom.cell(r_idx, c_i, val)
    wb.save(out_xlsx)


def _init_and_run_p0_p1(run_id: str, xlsx_path: str, extra_p0_args: list[str] | None = None) -> tuple[str, dict, dict]:
    run_dir = os.path.join(SPRINT2_DIR, run_id)
    final_dir = os.path.join(run_dir, "final_sandbox")
    shutil.rmtree(run_dir, ignore_errors=True)
    run_cmd([PY, ORCH_SCRIPT, "init", "--run-dir", run_dir, "--final-dir", final_dir, "--input", xlsx_path])
    p0_cmd = [PY, P0_SCRIPT, "--input", xlsx_path, "--run-dir", run_dir]
    if extra_p0_args:
        p0_cmd.extend(extra_p0_args)
    run_cmd(p0_cmd)
    run_cmd([PY, QA_SCRIPT, "--phase", "P0", "--run-dir", run_dir])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P0"])

    run_cmd([PY, ORCH_SCRIPT, "check-unlock", "--run-dir", run_dir, "--phase", "P1"])
    run_cmd([PY, P1_SCRIPT, "--run-dir", run_dir])
    run_cmd([PY, QA_SCRIPT, "--phase", "P1", "--run-dir", run_dir])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P1"])

    with open(os.path.join(run_dir, "P0", "p0_inspection.json"), "r", encoding="utf-8") as fp:
        p0 = json.load(fp)
    with open(os.path.join(run_dir, "P1", "p1_cost_baseline.json"), "r", encoding="utf-8") as fp:
        p1 = json.load(fp)
    return run_dir, p0, p1


def _build_3layer_clean_base_xlsx(out_xlsx: str) -> None:
    ctx = {
        "目标主研究对象": "工业流体泵阀集成模组 (ASSY-FLUID-MOD-01)",
        "VAVE研究边界层": "L1_FULL",
        "预估年产量 Q": 100000,
        "剩余生命周期 L": 5,
        "目标单件降本率": 0.10,
        "允许最长静态回收期": 18,
        "强制法规与冻结硬点": "ISO 16750耐压密封 / 4xM8壳体安装硬点冻结",
        "总成合同/目标总价": None,
    }
    rows = [
        [1, "流体模组", "—", "ASSY-FLUID-MOD-01", "工业流体泵阀总成", 1, "总成工序", "", "assembly", None, None, None, None, 0, "", None, "无实价-待估算", "统领流体泵送与电磁控制", "Y", "C-隐蔽不可见", "3层基准", None],
        [2, "流体模组", "ASSY-FLUID-MOD-01", "SUB-FLUID-DRIVE-01", "流体驱动子组件", 1, "子组件", "", "assembly", None, None, None, None, 0, "", None, "无实价-待估算", "驱动流体增压", "Y", "C-隐蔽不可见", "L2驱动", None],
        [3, "流体模组", "SUB-FLUID-DRIVE-01", "BOP-FLUID-MOTOR-01", "无刷驱动电机", 1, "外购BOP", "", "bop_std", 0.45, None, None, None, 0, "无", None, "无实价-待估算", "提供旋转动力", "Y", "C-隐蔽不可见", "BOP", None],
        [3, "流体模组", "SUB-FLUID-DRIVE-01", "CMP-FLUID-BRKT-01", "金属安装支架", 1, "自制件", "CRS-DC04", "stamping", 1.15, 2.5, 0.12, 2, 0, "电镀锌", None, "无实价-待估算", "固定驱动电机", "N", "C-隐蔽不可见", "支架", None],
        [3, "流体模组", "SUB-FLUID-DRIVE-01", "BOP-FLUID-SCR-01", "紧固螺钉", 4, "外购BOP", "", "bop_std", 0.01, None, None, None, 0, "无", None, "无实价-待估算", "锁紧支架", "N", "C-隐蔽不可见", "螺钉", None],
        [2, "流体模组", "ASSY-FLUID-MOD-01", "SUB-FLUID-HSG-01", "流体腔体与阀体子组件", 1, "子组件", "", "assembly", None, None, None, None, 0, "", None, "无实价-待估算", "形成密封腔体并标识", "Y", "C-隐蔽不可见", "L2腔体", None],
        [3, "流体模组", "SUB-FLUID-HSG-01", "CMP-FLUID-BODY-01", "主压铸阀体", 1, "自制件", "Al-ADC12", "die_casting", 0.20, None, 0.08, None, 0, "无", None, "无实价-待估算", "主耐压流道与定位", "Y", "C-隐蔽不可见", "主体", None],
        [3, "流体模组", "SUB-FLUID-HSG-01", "CMP-FLUID-COVER-01", "注塑防护上盖", 1, "自制件", "PA66-GF30", "injection", 0.35, None, 0.10, None, 0, "激光蚀刻Logo", None, "无实价-待估算", "封闭上盖并携带C区标识", "N", "C-隐蔽不可见", "上盖", None],
        [3, "流体模组", "SUB-FLUID-HSG-01", "CMP-FLUID-SEAL-01", "EPDM静密封圈", 1, "自制件", "EPDM", "molding", 0.15, None, 0.06, None, 0, "无", None, "无实价-待估算", "防渗漏密封", "N", "C-隐蔽不可见", "密封", None],
        [3, "流体模组", "SUB-FLUID-HSG-01", "CMP-FLUID-BUSBAR-01", "高压导电排", 1, "自制件", "CuSn6", "stamping", 0.22, 1.0, 0.06, 2, 0, "局部镀银", None, "无实价-待估算", "传导电机驱动电流", "N", "C-隐蔽不可见", "导电排", None],
    ]
    _write_workbook(out_xlsx, ctx, rows)


def _build_3layer_clean_payloads(p1: dict) -> tuple[dict, dict]:
    p2 = {
        "p2a": {
            "functions": [
                {"fn_id": "F-L1", "fn_name": "保障 + 流体可靠泵送与耐压安全", "l2_sub": "L1总成", "why_parent": "ISO 16750", "interface_flow": "统领IF-01/02", "carrier_part_nos": ["ASSY-FLUID-MOD-01"], "safety_reg_flag": "Y", "test1": "Y", "test2": "Y", "test3": "N", "is_high_level": True, "is_harmful": False, "evidence_source": "INPUT:RD-BOM输入表!R7"},
                {"fn_id": "F1", "fn_name": "泵送并耐压 + 主体流体增压循环", "l2_sub": "SUB-FLUID-DRIVE-01", "why_parent": "F-L1", "interface_flow": "IF-01驱动流体", "carrier_part_nos": ["BOP-FLUID-MOTOR-01", "CMP-FLUID-BODY-01", "PROC-SUB-FLUID-DRIVE-01", "PROC-ASSY-FLUID-MOD-01-ASSY"], "safety_reg_flag": "Y", "test1": "Y", "test2": "Y", "test3": "N", "evidence_source": "INPUT:RD-BOM输入表!R9,R13"},
                {"fn_id": "F2", "fn_name": "支撑并定位 + 驱动电机支架固定", "l2_sub": "SUB-FLUID-DRIVE-01", "why_parent": "F1", "interface_flow": "IF-02支撑", "carrier_part_nos": ["CMP-FLUID-BRKT-01", "BOP-FLUID-SCR-01"], "safety_reg_flag": "N", "test1": "N", "test2": "Y", "test3": "N", "evidence_source": "INPUT:RD-BOM输入表!R10,R11"},
                {"fn_id": "F3", "fn_name": "传导 + 电机高压驱动电流", "l2_sub": "SUB-FLUID-HSG-01", "why_parent": "F1", "interface_flow": "IF-01供电", "carrier_part_nos": ["CMP-FLUID-BUSBAR-01"], "safety_reg_flag": "N", "test1": "N", "test2": "Y", "test3": "N", "evidence_source": "INPUT:RD-BOM输入表!R16"},
                {"fn_id": "F4", "fn_name": "密封并防腐 + 腔体水尘与金属防护", "l2_sub": "SUB-FLUID-HSG-01", "why_parent": "F1", "interface_flow": "IF-02包裹防护", "carrier_part_nos": ["CMP-FLUID-COVER-01", "CMP-FLUID-SEAL-01", "PROC-SUB-FLUID-HSG-01"], "safety_reg_flag": "Y", "test1": "N", "test2": "Y", "test3": "Y", "evidence_source": "INPUT:RD-BOM输入表!R14,R15"},
                {"fn_id": "F5", "fn_name": "展示 + C区隐蔽上盖激光Logo标识", "l2_sub": "SUB-FLUID-HSG-01", "why_parent": "—", "interface_flow": "无", "carrier_part_nos": ["CMP-FLUID-COVER-01"], "safety_reg_flag": "N", "test1": "N", "test2": "N", "test3": "Y", "evidence_source": "INPUT:RD-BOM输入表!R14"},
                {"fn_id": "H1", "fn_name": "引发 + 分体金属支架叠装公差偏移", "l2_sub": "SUB-FLUID-DRIVE-01", "why_parent": "F2", "interface_flow": "伴随IF-02", "carrier_part_nos": ["CMP-FLUID-BRKT-01", "BOP-FLUID-SCR-01"], "safety_reg_flag": "N", "test1": "N", "test2": "N", "test3": "Y", "is_harmful": True, "evidence_source": "SOP:SOP-E2#2.1"},
            ],
            "interfaces": [
                {"id": "IF-01", "flow": "DRIVE(F1) -> BODY(F1)", "type": "流体压力与电流流", "risk": "密封渗漏"},
                {"id": "IF-02", "flow": "BRKT(F2) <-> BODY(F1)", "type": "机械支撑定位流", "risk": "H1公差偏移"},
            ],
        },
        "p2b": {
            "arbitration_logs": [
                {"pair": "F2 vs F4", "round1_values": [2, 2, 0, 2, 3], "range": 3, "resolution": "R3/R5对齐C区非核心支架与耐压密封优先级后极差收敛至<=2"},
            ],
            "experts": [
                {
                    "role": "R1-研发(RD)", "criteria": "不可替代性",
                    "round1_upper_triangle": [[0, 4, 4, 4], [0, 0, 1, 2], [0, 0, 0, 2], [0, 0, 0, 0]],
                    "upper_triangle": [[0, 4, 4, 4], [0, 0, 1, 2], [0, 0, 0, 2], [0, 0, 0, 0]],
                },
                {
                    "role": "R2-工艺(ME)", "criteria": "装配防错",
                    "round1_upper_triangle": [[0, 4, 4, 4], [0, 0, 1, 2], [0, 0, 0, 2], [0, 0, 0, 0]],
                    "upper_triangle": [[0, 4, 4, 4], [0, 0, 1, 2], [0, 0, 0, 2], [0, 0, 0, 0]],
                },
                {
                    "role": "R3-质法(QE)", "criteria": "耐压法规S",
                    "round1_upper_triangle": [[0, 4, 4, 4], [0, 0, 1, 0], [0, 0, 0, 2], [0, 0, 0, 0]],
                    "upper_triangle": [[0, 4, 4, 4], [0, 0, 1, 1], [0, 0, 0, 2], [0, 0, 0, 0]],
                },
                {
                    "role": "R4-成本(CE)", "criteria": "替代弹性",
                    "round1_upper_triangle": [[0, 4, 4, 4], [0, 0, 1, 2], [0, 0, 0, 2], [0, 0, 0, 0]],
                    "upper_triangle": [[0, 4, 4, 4], [0, 0, 1, 2], [0, 0, 0, 2], [0, 0, 0, 0]],
                },
                {
                    "role": "R5-市场(Sales)", "criteria": "客户感知",
                    "round1_upper_triangle": [[0, 4, 4, 4], [0, 0, 1, 3], [0, 0, 0, 2], [0, 0, 0, 0]],
                    "upper_triangle": [[0, 4, 4, 4], [0, 0, 1, 2], [0, 0, 0, 2], [0, 0, 0, 0]],
                },
            ],
        },
        "p2c": {
            "function_worth": {
                "F1": {"worth_share": 0.22, "worth_basis": "对标标准集成流体阀体最低必要成本"},
                "F2": {"worth_share": 0.04, "worth_basis": "压铸一体定位耳可取代独立支架"},
                "F3": {"worth_share": 0.14, "worth_basis": "选镀锡铜排满足导电最低必要成本"},
                "F4": {"worth_share": 0.12, "worth_basis": "模内密封方案最低必要成本"},
            },
            "allocations": [
                {"part_no": "BOP-FLUID-MOTOR-01", "rule": "RULE-1", "weights": {"F1": 1.0}, "basis": "电机服务F1主泵送"},
                {"part_no": "CMP-FLUID-BRKT-01", "rule": "RULE-2", "surface_fn": "F4", "base_weights": {"F2": 1.0}, "basis": "F4=电镀锌; 基体归F2"},
                {"part_no": "BOP-FLUID-SCR-01", "rule": "RULE-1", "weights": {"F2": 1.0}, "basis": "螺钉归F2固定"},
                {"part_no": "CMP-FLUID-BODY-01", "rule": "RULE-1", "weights": {"F1": 1.0}, "basis": "压铸主阀体归F1"},
                {"part_no": "CMP-FLUID-COVER-01", "rule": "RULE-2", "surface_fn": "F5", "base_weights": {"F4": 1.0}, "basis": "F5=激光Logo; 壳体归F4"},
                {"part_no": "CMP-FLUID-SEAL-01", "rule": "RULE-1", "weights": {"F4": 1.0}, "basis": "密封圈归F4"},
                {"part_no": "CMP-FLUID-BUSBAR-01", "rule": "RULE-2", "surface_fn": "F4", "base_weights": {"F3": 1.0}, "basis": "F4=镀银抗蚀; 铜排基体归F3"},
                {"part_no": "PROC-SUB-FLUID-DRIVE-01", "rule": "RULE-4", "weights": {"F1": 0.5, "F2": 0.5}, "basis": "驱动子组件装配工步各半"},
                {"part_no": "PROC-SUB-FLUID-HSG-01", "rule": "RULE-4", "weights": {"F3": 0.4, "F4": 0.6}, "basis": "腔体密封与铜排装配占比"},
                {"part_no": "PROC-ASSY-FLUID-MOD-01-ASSY", "rule": "RULE-4", "weights": {"F1": 0.6, "F3": 0.2, "F4": 0.2}, "basis": "总成合装EOL工步"},
            ],
        },
        "p2d": {
            "routing": [
                {"fn_id": "F1", "fn_name": "泵送并耐压 + 主体流体增压循环", "node_class": "① 主基本功能(保护)", "why_parent": "FH", "p3_route": "P3-1 仅提产线良率", "fmea_s_chain": "F1失效 → 流体泄漏失效 → S=9"},
                {"fn_id": "F2", "fn_name": "支撑并定位 + 驱动电机支架固定", "node_class": "② 辅助功能(低VI)", "why_parent": "F1", "p3_route": "P3-1/P3-2 一体压铸裁剪支架与螺钉", "fmea_s_chain": "F2失效 → 电机偏心磨损 → S=7"},
                {"fn_id": "F3", "fn_name": "传导 + 电机高压驱动电流", "node_class": "② 辅助功能(镀层过剩)", "why_parent": "F1", "p3_route": "P3-5 镀银切镀锡", "fmea_s_chain": "F3失效 → 过热断路 → S=8"},
                {"fn_id": "F4", "fn_name": "密封并防腐 + 腔体水尘与金属防护", "node_class": "③ 衍生功能", "why_parent": "F1", "p3_route": "P3-1/P3-3 密封集约化", "fmea_s_chain": "F4失效 → 渗漏 → S=7"},
                {"fn_id": "F5", "fn_name": "展示 + C区隐蔽上盖激光Logo标识", "node_class": "④ 冗余孤岛(ELIM)", "why_parent": "—", "p3_route": "P3-4 ECRS直砍Logo", "fmea_s_chain": "F5失效 → 零后果 → S=1"},
                {"fn_id": "H1", "fn_name": "引发 + 分体金属支架叠装公差偏移", "node_class": "⑤ 有害副作用", "why_parent": "F2", "p3_route": "P3-2 TRIZ组件裁剪", "fmea_s_chain": "H1公差累积 → S=7"},
            ]
        },
    }

    lines = {x["part_no"]: x for x in p1["lines"]}
    ci_brkt = lines["CMP-FLUID-BRKT-01"]["ci_share"]
    ci_scr = lines["BOP-FLUID-SCR-01"]["ci_share"]
    ci_seal = lines["CMP-FLUID-SEAL-01"]["ci_share"]
    fin_cov = lines["CMP-FLUID-COVER-01"]["finish_cost"] / p1["est_index_sum"]
    fin_bus = lines["CMP-FLUID-BUSBAR-01"]["finish_cost"] / p1["est_index_sum"]
    ci_body = lines["CMP-FLUID-BODY-01"]["ci_share"]

    p3 = {
        "pages": {
            "P3-1": {
                "method_name": "P3-1 第一性原理",
                "ammo_pack": {"targets": ["F2", "F4", "H1"]},
                "reasoning_matrix": [
                    {"reasoning_id": "FP-R1", "target_fn_id": "F2", "governing_physics_equation": "压铸Al-ADC12一体凸台抗剪强度 τ=F/A >= 35MPa", "challenged_legacy_assumption": "质疑必须独立冲压钢支架+4螺钉固定电机", "theoretical_minimum_limit": "在压铸阀体上直接延伸一体安装凸台"},
                    {"reasoning_id": "FP-R2", "target_fn_id": "F1", "governing_physics_equation": "压铸模温梯度ΔT优化浇道良率", "challenged_legacy_assumption": "默认85%压铸机加工良率不可再提", "theoretical_minimum_limit": "保持壁厚不降仅提升流道良率节省6%"},
                ],
                "ideas": [
                    {
                        "idea_id": "FLUID-FP-01", "source_method": "P3-1 第一性原理", "optimization_level": "L2跨组件架构级",
                        "target_fn_ids": ["F2", "H1"], "target_part_nos": ["CMP-FLUID-BRKT-01", "BOP-FLUID-SCR-01", "CMP-FLUID-BODY-01"],
                        "source_p2_channel": "LV-B", "fast_route_ref": "F2/H1 -> P3-1一体压铸裁剪", "derived_from_reasoning_id": "FP-R1", "bom_feature_anchor": "process=stamping; material=CRS-DC04",
                        "offsetting_cost_risk": "需增加Al-ADC12阀体模具局部滑块抽芯约6万元(B账计入)",
                        "tooling_b_cny": 60000, "validation_c_cny": 25000, "bc_cost_grade": "ESTIMATED_ENGINEERING", "bc_cost_source": "同类压铸模具滑块及台架试验类比估算", "lead_time_months": 3, "currency": "CNY",
                        "description": "在Al-ADC12主阀体压铸模增设一体定位凸台，取消独立金属支架与4颗螺钉",
                        "estimated_saving_pct": round(ci_brkt + ci_scr, 4), "saving_derivation": "CALC:CI(CMP-FLUID-BRKT-01)+CI(BOP-FLUID-SCR-01)",
                        "overlap_cluster_id": "C-BRKT", "evidence_source": "SOP:SOP-I1#2", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "FLUID-FP-02", "source_method": "P3-1 第一性原理", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F1"], "target_part_nos": ["CMP-FLUID-BODY-01"],
                        "source_p2_channel": "PROTECT", "fast_route_ref": "F1 -> P3-1 仅提良率", "derived_from_reasoning_id": "FP-R2", "bom_feature_anchor": "process=die_casting; material=Al-ADC12",
                        "action_type": "process_efficiency", "functional_equivalence_proof": "主耐压截面与壁厚100%保持不变，仅优化模流排渣口提升压铸良率",
                        "offsetting_cost_risk": "流道改模费用约1.5万元，不影响承压厚度",
                        "tooling_b_cny": 15000, "validation_c_cny": 5000, "bc_cost_grade": "ESTIMATED_ENGINEERING", "bc_cost_source": "模具浇排系统修模费用工程类比估算", "lead_time_months": 1.5, "currency": "CNY",
                        "description": "PROTECT合规工艺提效：优化Al-ADC12压铸浇排系统提升良率降低废料损",
                        "estimated_saving_pct": round(0.06 * ci_body, 4), "saving_derivation": "CALC:0.06*CI(CMP-FLUID-BODY-01)",
                        "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I1#2", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                ],
            },
            "P3-2": {
                "method_name": "P3-2 TRIZ矛盾与裁剪",
                "ammo_pack": {"targets": ["F2", "H1", "F4"]},
                "reasoning_matrix": [
                    {"reasoning_id": "TRIZ-R1", "triz_tool": "TRIMMING", "target_or_harmful_node": "H1 (CMP-FLUID-BRKT-01)", "trimmed_part_and_new_carrier_or_improving_worsening_params": "裁剪独立金属支架并将定位功能转嫁给Al-ADC12主阀体", "inventive_principle_no_and_name": "裁剪法则B + #5 合并"},
                    {"reasoning_id": "TRIZ-R2", "triz_tool": "TECH_CONTRADICTION", "target_or_harmful_node": "F4", "trimmed_part_and_new_carrier_or_improving_worsening_params": "改善密封装配复杂性 vs 恶化耐压稳定性", "inventive_principle_no_and_name": "#3 局部质量 (Local Quality)"},
                ],
                "ideas": [
                    {
                        "idea_id": "FLUID-TRIZ-01", "source_method": "P3-2 TRIZ", "optimization_level": "L2跨组件架构级",
                        "target_fn_ids": ["F2", "H1"], "target_part_nos": ["CMP-FLUID-BRKT-01", "CMP-FLUID-BODY-01"],
                        "source_p2_channel": "H*", "fast_route_ref": "H1 -> P3-2 TRIZ组件裁剪", "derived_from_reasoning_id": "TRIZ-R1", "bom_feature_anchor": "process=stamping; finish=电镀锌",
                        "offsetting_cost_risk": "同C-BRKT簇，需同步校核压铸凸台耐振",
                        "tooling_b_cny": 60000, "validation_c_cny": 20000, "bc_cost_grade": "ESTIMATED_ENGINEERING", "bc_cost_source": "凸台改模及振动台架工程估算", "lead_time_months": 3, "currency": "CNY",
                        "description": "TRIZ裁剪独立支架消除H1叠装公差偏移",
                        "estimated_saving_pct": round(ci_brkt, 4), "saving_derivation": "CALC:CI(CMP-FLUID-BRKT-01)",
                        "overlap_cluster_id": "C-BRKT", "evidence_source": "SOP:SOP-I2#2", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "FLUID-TRIZ-02", "source_method": "P3-2 TRIZ", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F4"], "target_part_nos": ["CMP-FLUID-SEAL-01"],
                        "source_p2_channel": "LV-A", "fast_route_ref": "F4 -> P3-1/P3-3 密封集约化", "derived_from_reasoning_id": "TRIZ-R2", "bom_feature_anchor": "material=EPDM; process=molding",
                        "offsetting_cost_risk": "改截面需重新验证-40~120C密封压缩永久变形",
                        "tooling_b_cny": 12000, "validation_c_cny": 15000, "bc_cost_grade": "ESTIMATED_ENGINEERING", "bc_cost_source": "EPDM模具修改及高低温试验类比估算", "lead_time_months": 2, "currency": "CNY",
                        "description": "应用#3局部质量优化EPDM密封圈截面空腔比减少15%胶料消耗",
                        "estimated_saving_pct": round(0.15 * ci_seal, 4), "saving_derivation": "CALC:0.15*CI(CMP-FLUID-SEAL-01)",
                        "overlap_cluster_id": "C-SEAL", "evidence_source": "SOP:SOP-I2#2", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                ],
            },
            "P3-3": {
                "method_name": "P3-3 竞品拆解对标",
                "has_physical_teardown_report": False,
                "ammo_pack": {"targets": ["F4"]},
                "reasoning_matrix": [
                    {"reasoning_id": "BM-R1", "dimension": "密封材料", "baseline_spec": "专用模压EPDM圈", "benchmark_a_spec": "跨平台标准O型密封圈", "benchmark_route_action": "DIRECT_ADOPT", "teardown_verified": False},
                ],
                "ideas": [
                    {
                        "idea_id": "FLUID-BM-01", "source_method": "P3-3 竞品对标", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F4"], "target_part_nos": ["CMP-FLUID-SEAL-01"],
                        "source_p2_channel": "LV-A", "fast_route_ref": "F4 -> P3-3 密封集约化", "derived_from_reasoning_id": "BM-R1", "bom_feature_anchor": "material=EPDM; process=molding",
                        "offsetting_cost_risk": "需核验标准O型圈沟槽尺寸适配",
                        "tooling_b_cny": 8000, "validation_c_cny": 10000, "bc_cost_grade": "ESTIMATED_ENGINEERING", "bc_cost_source": "标准件匹配试装及试验类比估算", "lead_time_months": 1.5, "currency": "CNY",
                        "description": "对标行业通用平台EPDM密封圈集采替代专用开模件",
                        "estimated_saving_pct": round(0.12 * ci_seal, 4), "saving_derivation": "CALC:0.12*CI(CMP-FLUID-SEAL-01)",
                        "overlap_cluster_id": "C-SEAL-PLAT", "evidence_source": "SOP:SOP-I3#2", "yellow_signs": ["YS_NO_TEARDOWN_TRUTH"],
                    },
                ],
            },
            "P3-4": {
                "method_name": "P3-4 DFMA与ECRS",
                "ammo_pack": {"targets": ["F5"]},
                "reasoning_matrix": [
                    {"reasoning_id": "DFMA-R1", "scan_part_no": "CMP-FLUID-COVER-01", "q1_motion": "N", "q2_diff_material": "N", "q3_service": "N", "q4_reg_boundary": "N", "ecrs_action": "E", "rationale": "C区隐蔽上盖激光蚀刻Logo无客户与法规需求，直接E-取消"},
                ],
                "ideas": [
                    {
                        "idea_id": "FLUID-DFMA-01", "source_method": "P3-4 DFMA+ECRS", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F5"], "target_part_nos": ["CMP-FLUID-COVER-01"],
                        "source_p2_channel": "ELIM", "fast_route_ref": "F5 -> P3-4 ECRS直砍Logo", "derived_from_reasoning_id": "DFMA-R1", "bom_feature_anchor": "finish=激光蚀刻Logo; vis=C",
                        "offsetting_cost_risk": "零增本；改用既有注塑模腔日历章追溯",
                        "tooling_b_cny": 2000, "validation_c_cny": 0, "bc_cost_grade": "ESTIMATED_ENGINEERING", "bc_cost_source": "注塑模腔日期章蚀刻改造估算", "lead_time_months": 0.5, "currency": "CNY",
                        "description": "ECRS取消C-隐蔽区上盖激光蚀刻Logo工序",
                        "estimated_saving_pct": round(fin_cov, 4), "saving_derivation": "CALC:FINISH_CI(CMP-FLUID-COVER-01)",
                        "overlap_cluster_id": "C-LOGO", "evidence_source": "SOP:SOP-I4#2", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                ],
            },
            "P3-5": {
                "method_name": "P3-5 材工切换与平台化",
                "ammo_pack": {"targets": ["F3"]},
                "reasoning_matrix": [
                    {"reasoning_id": "MPS-R1", "current_spec": "局部镀银(165元/m2)", "candidate_spec": "高可靠镀锡(28元/m2)", "dict_rate_delta": "-137元/m2 (-83%)", "boundary_limits": "接触电阻<=20mOhm", "mandatory_dv_pv_gate": "2000h双85湿热盐雾DV"},
                ],
                "ideas": [
                    {
                        "idea_id": "FLUID-MPS-01", "source_method": "P3-5 材工平台", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F3"], "target_part_nos": ["CMP-FLUID-BUSBAR-01"],
                        "source_p2_channel": "LV-B", "fast_route_ref": "F3 -> P3-5 镀银切镀锡", "derived_from_reasoning_id": "MPS-R1", "bom_feature_anchor": "finish=局部镀银; material=CuSn6",
                        "offsetting_cost_risk": "需增加抗氧化钝化后处理工序约0.02元/件及DV试验费",
                        "tooling_b_cny": 5000, "validation_c_cny": 30000, "bc_cost_grade": "ESTIMATED_ENGINEERING", "bc_cost_source": "镀锡工艺切线及双85DV试验类比估算", "lead_time_months": 2.5, "currency": "CNY",
                        "description": "消除镀银过剩，将导电排切换为高抗蚀镀锡(28元/m2)",
                        "estimated_saving_pct": round(fin_bus * (1.0 - 28.0 / 165.0), 4), "saving_derivation": "CALC:FINISH_CI(CMP-FLUID-BUSBAR-01)*(1-28/165)",
                        "overlap_cluster_id": "C-BUSBAR-TIN", "evidence_source": "SOP:SOP-I5#2", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                ],
            },
        }
    }
    return p2, p3


def _run_p2_and_qa(run_dir: str, p2_data: dict) -> dict:
    run_cmd([PY, ORCH_SCRIPT, "check-unlock", "--run-dir", run_dir, "--phase", "P2"])
    p2_in = os.path.join(run_dir, "P2", "_p2_input.json")
    os.makedirs(os.path.dirname(p2_in), exist_ok=True)
    with open(p2_in, "w", encoding="utf-8") as fp:
        json.dump(p2_data, fp, ensure_ascii=False, indent=2)
    run_cmd([PY, P2_SCRIPT, "--run-dir", run_dir, "--p2-input", p2_in])
    run_cmd([PY, QA_SCRIPT, "--phase", "P2", "--run-dir", run_dir])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P2"])
    with open(os.path.join(run_dir, "P2", "p2c_value_matrix.json"), "r", encoding="utf-8") as fp:
        return json.load(fp)


def _run_p3_and_qa(run_dir: str, p3_data: dict) -> dict:
    run_cmd([PY, ORCH_SCRIPT, "check-unlock", "--run-dir", run_dir, "--phase", "P3"])
    p3_in = os.path.join(run_dir, "P3", "_p3_input.json")
    os.makedirs(os.path.dirname(p3_in), exist_ok=True)
    with open(p3_in, "w", encoding="utf-8") as fp:
        json.dump(p3_data, fp, ensure_ascii=False, indent=2)
    run_cmd([PY, P3_SCRIPT, "--run-dir", run_dir, "--p3-input", p3_in])
    run_cmd([PY, QA_SCRIPT, "--phase", "P3", "--run-dir", run_dir])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P3"])
    with open(os.path.join(run_dir, "P3", "p3_6_convergence_pool.json"), "r", encoding="utf-8") as fp:
        return json.load(fp)


def test_tc_fix_05_mixed_quote() -> None:
    print("[TC-FIX-05] 混合报价模式 COST_L1_MIXED (部分实价 + 部分四段式估算) ...")
    ctx = {
        "目标主研究对象": "混价泵阀总成 (ASSY-MIXED-01)",
        "VAVE研究边界层": "L1_FULL",
        "预估年产量 Q": 50000,
        "剩余生命周期 L": 4,
        "目标单件降本率": 0.10,
        "允许最长静态回收期": 18,
        "强制法规与冻结硬点": "耐压密封硬点",
        "总成合同/目标总价": None,
    }
    rows = [
        [1, "混价总成", "—", "ASSY-MIXED-01", "混价测试总成", 1, "总成工序", "", "assembly", None, None, None, None, 0, "", None, "无实价", "统领", "Y", "C-隐蔽不可见", "", None],
        # Priced self-made part: omits surface_area_m2 and finish_intent!
        [2, "混价总成", "ASSY-MIXED-01", "CMP-MIX-Q1", "带实价自制阀体", 1, "自制件", "Al-ADC12", "die_casting", 0.50, None, None, None, 0, "", 45.0, "供应商ERP报价#2026", "承压", "Y", "C-隐蔽不可见", "", None],
        # Unpriced self-made part: full geometry/dict provided
        [2, "混价总成", "ASSY-MIXED-01", "CMP-MIX-E1", "待估算支架", 1, "自制件", "CRS-DC04", "stamping", 0.25, 1.5, 0.05, 2, 0, "电镀锌", None, "待估算", "支撑", "N", "C-隐蔽不可见", "", None],
        [2, "混价总成", "ASSY-MIXED-01", "BOP-MIX-SEAL-01", "密封圈", 1, "外购BOP", "", "bop_std", 0.02, None, None, None, 0, "无", 3.5, "采购合同", "密封", "N", "C-隐蔽不可见", "", None],
    ]
    xlsx_ok = os.path.join(SPRINT2_DIR, "tc05_mixed.xlsx")
    _write_workbook(xlsx_ok, ctx, rows)
    _, p0, p1 = _init_and_run_p0_p1("tc05_pass", xlsx_ok)
    assert p0["cost_mode"] == "COST_L1_MIXED" and "YS_MIXED_QUOTE_PARTIAL_EST" in p0["yellow_signs"]
    assert p1["cost_mode"] == "COST_L1_MIXED" and abs(p1["ci_sum"] - 1.0) < 1e-6
    assert "YS_MIXED_QUOTE_PARTIAL_EST" in p1["yellow_signs"]

    # Negative: unpriced self-made part missing surface_area_m2 -> P0 BLOCKED
    rows_bad = json.loads(json.dumps(rows))
    rows_bad[2][11] = None
    xlsx_bad = os.path.join(SPRINT2_DIR, "tc05_mixed_bad.xlsx")
    _write_workbook(xlsx_bad, ctx, rows_bad)
    bad_dir = os.path.join(SPRINT2_DIR, "tc05_bad")
    run_cmd([PY, P0_SCRIPT, "--input", xlsx_bad, "--run-dir", bad_dir], expect_rc=2)
    print("  -> PASS (COST_L1_MIXED P0/P1/QA全绿归一化; 无实价缺几何被P0硬阻断)")


def test_tc_fix_06_multi_assy_isolation() -> None:
    print("[TC-FIX-06] 多总成工作簿 --target-assembly 作用域隔离与跨总成共享件号 ...")
    ctx = {
        "目标主研究对象": "目标总成A (ASSY-ISO-A)",
        "VAVE研究边界层": "L1_FULL",
        "预估年产量 Q": 80000,
        "剩余生命周期 L": 5,
        "目标单件降本率": 0.10,
        "允许最长静态回收期": 18,
        "强制法规与冻结硬点": "标准安装硬点",
        "总成合同/目标总价": None,
    }
    rows = [
        [1, "模块A", "—", "ASSY-ISO-A", "总成A", 1, "总成工序", "", "assembly", None, None, None, None, 0, "", None, "待估", "主功能A", "Y", "C-隐蔽不可见", "", None],
        [2, "模块A", "ASSY-ISO-A", "CMP-ISO-A1", "A支架", 1, "自制件", "CRS-DC04", "stamping", 0.30, 1.5, 0.06, 2, 0, "无", None, "待估", "支撑", "N", "C-隐蔽不可见", "", None],
        [2, "模块A", "ASSY-ISO-A", "BOP-ISO-M6-BOLT", "通用M6螺栓", 2, "外购BOP", "", "bop_std", 0.02, None, None, None, 0, "无", None, "待估", "紧固", "N", "C-隐蔽不可见", "", None],
        # Bypass assembly B: missing net weight AND shares BOP-ISO-M6-BOLT!
        [1, "模块B", "—", "ASSY-ISO-B", "旁路总成B", 1, "总成工序", "", "assembly", None, None, None, None, 0, "", None, "待估", "主功能B", "N", "C-隐蔽不可见", "", None],
        [2, "模块B", "ASSY-ISO-B", "CMP-ISO-B1", "B缺净重件", 1, "自制件", "CRS-DC04", "stamping", None, 1.5, 0.06, 2, 0, "无", None, "待估", "支撑", "N", "C-隐蔽不可见", "", None],
        [2, "模块B", "ASSY-ISO-B", "BOP-ISO-M6-BOLT", "通用M6螺栓", 4, "外购BOP", "", "bop_std", 0.02, None, None, None, 0, "无", None, "待估", "紧固", "N", "C-隐蔽不可见", "", None],
    ]
    xlsx = os.path.join(SPRINT2_DIR, "tc06_multi.xlsx")
    _write_workbook(xlsx, ctx, rows)
    _, p0, _ = _init_and_run_p0_p1("tc06_assy_a", xlsx, ["--target-assembly", "ASSY-ISO-A"])
    assert p0["target_assembly"] == "ASSY-ISO-A"
    # Targeting ASSY-ISO-B must fail due to missing net weight
    run_cmd([PY, P0_SCRIPT, "--input", xlsx, "--run-dir", os.path.join(SPRINT2_DIR, "tc06_assy_b"), "--target-assembly", "ASSY-ISO-B"], expect_rc=2)
    print("  -> PASS (ASSY-ISO-A 正常PASS且共享BOP不误报重; 切换ASSY-ISO-B准确阻断)")


def test_tc_fix_07_bop_boundary_and_host() -> None:
    print("[TC-FIX-07] BOP词边界正则、非叶自制/空子组件阻断与上下文主持岗位自签警报 ...")
    ctx = {
        "目标主研究对象": "词边界测试总成 (ASSY-BND-01)",
        "VAVE研究边界层": "L1_FULL",
        "预估年产量 Q": 50000,
        "剩余生命周期 L": 5,
        "目标单件降本率": 0.10,
        "允许最长静态回收期": 18,
        "强制法规与冻结硬点": "硬点",
        "总成合同/目标总价": None,
    }
    # 1. BOP-SWITCHBACK-CVR / SPINDLE must NOT match SW / PIN!
    rows_sw = [
        [1, "边界模块", "—", "ASSY-BND-01", "边界总成", 1, "总成工序", "", "assembly", None, None, None, None, 0, "", None, "待估", "功能", "N", "C-隐蔽不可见", "", None],
        [2, "边界模块", "ASSY-BND-01", "BOP-SWITCHBACK-CVR", "折返护盖外购件", 1, "外购BOP", "", "bop_std", 0.05, None, None, None, 0, "无", None, "待估", "防护", "N", "C-隐蔽不可见", "", None],
    ]
    xlsx_sw = os.path.join(SPRINT2_DIR, "tc07_sw.xlsx")
    _write_workbook(xlsx_sw, ctx, rows_sw)
    pr_sw = run_cmd([PY, P0_SCRIPT, "--input", xlsx_sw, "--run-dir", os.path.join(SPRINT2_DIR, "tc07_sw")], expect_rc=2)
    assert "BLOCKED" in pr_sw.stdout

    # 2. Non-leaf 自制件 must be blocked
    rows_nl = [
        [1, "边界模块", "—", "ASSY-BND-01", "边界总成", 1, "总成工序", "", "assembly", None, None, None, None, 0, "", None, "待估", "功能", "N", "C-隐蔽不可见", "", None],
        [2, "边界模块", "ASSY-BND-01", "CMP-NONLEAF-01", "带子件的自制件", 1, "自制件", "CRS-DC04", "stamping", 0.5, 1.5, 0.1, 2, 0, "无", None, "待估", "支撑", "N", "C-隐蔽不可见", "", None],
        [3, "边界模块", "CMP-NONLEAF-01", "CMP-DEMO-PIN3X-01", "带数字后缀销轴", 1, "外购BOP", "", "bop_std", 0.05, None, None, None, 0, "无", None, "待估", "定位", "N", "C-隐蔽不可见", "", None],
    ]
    xlsx_nl = os.path.join(SPRINT2_DIR, "tc07_nl.xlsx")
    _write_workbook(xlsx_nl, ctx, rows_nl)
    run_cmd([PY, P0_SCRIPT, "--input", xlsx_nl, "--run-dir", os.path.join(SPRINT2_DIR, "tc07_nl")], expect_rc=2)

    # 3. Empty 子组件 must be blocked
    rows_empty = [
        [1, "边界模块", "—", "ASSY-BND-01", "边界总成", 1, "总成工序", "", "assembly", None, None, None, None, 0, "", None, "待估", "功能", "N", "C-隐蔽不可见", "", None],
        [2, "边界模块", "ASSY-BND-01", "SUB-EMPTY-01", "空子组件", 1, "子组件", "", "assembly", None, None, None, None, 0, "", None, "待估", "空", "N", "C-隐蔽不可见", "", None],
        [2, "边界模块", "ASSY-BND-01", "CMP-DEMO-PIN3X-01", "数字后缀销轴", 1, "外购BOP", "", "bop_std", 0.05, None, None, None, 0, "无", None, "待估", "定位", "N", "C-隐蔽不可见", "", None],
    ]
    xlsx_em = os.path.join(SPRINT2_DIR, "tc07_em.xlsx")
    _write_workbook(xlsx_em, ctx, rows_empty)
    run_cmd([PY, P0_SCRIPT, "--input", xlsx_em, "--run-dir", os.path.join(SPRINT2_DIR, "tc07_em")], expect_rc=2)

    # 4. Valid PIN3X + context card host_home_post="RD" -> PASS with ANTI_SELF_SIGN_ALERT
    rows_ok = [
        [1, "边界模块", "—", "ASSY-BND-01", "边界总成", 1, "总成工序", "", "assembly", None, None, None, None, 0, "", None, "待估", "功能", "N", "C-隐蔽不可见", "", None],
        [2, "边界模块", "ASSY-BND-01", "CMP-DEMO-PIN3X-01", "数字后缀销轴", 1, "外购BOP", "", "bop_std", 0.05, None, None, None, 0, "无", None, "待估", "定位", "N", "C-隐蔽不可见", "", None],
    ]
    xlsx_rd = os.path.join(SPRINT2_DIR, "tc07_rd.xlsx")
    _write_workbook(xlsx_rd, ctx, rows_ok, extra_ctx_rows=[("主持部门与主持人岗位", "RD 研发主导")])
    _, p0_rd, _ = _init_and_run_p0_p1("tc07_rd_pass", xlsx_rd)
    assert p0_rd["host_home_post"] == "RD" and p0_rd["anti_self_sign_flag"] == "ANTI_SELF_SIGN_ALERT", p0_rd
    print("  -> PASS (SWITCHBACK拒误命中, PIN3X正常命中, 非叶自制/空子组件阻断, 上下文RD自动触发ANTI_SELF_SIGN_ALERT)")


def test_tc_fix_08_decoupled_proc_cost() -> None:
    print("[TC-FIX-08] 加工费与高价材解耦 + hole_count分段封顶 + 可选模具摊销 ...")
    ctx = {
        "目标主研究对象": "铜铝加工对比总成 (ASSY-WIRE-CMP-01)",
        "VAVE研究边界层": "L1_FULL",
        "预估年产量 Q": 100000,
        "剩余生命周期 L": 5,
        "目标单件降本率": 0.10,
        "允许最长静态回收期": 18,
        "强制法规与冻结硬点": "EMC",
        "总成合同/目标总价": None,
    }
    rows = [
        [1, "线束对比", "—", "ASSY-WIRE-CMP-01", "铜铝对比总成", 1, "总成工序", "", "wire_harness", None, None, None, None, 0, "", None, "待估", "传导", "Y", "C-隐蔽不可见", "", None, None],
        [2, "线束对比", "ASSY-WIRE-CMP-01", "CMP-WIRE-CU", "铜导体主线束", 1, "自制件", "Cu-Wire", "wire_harness", 1.0, None, 0.10, None, 0, "无", None, "待估", "导电", "Y", "C-隐蔽不可见", "", None, None],
        [2, "线束对比", "ASSY-WIRE-CMP-01", "CMP-WIRE-AL", "铝导体主线束", 1, "自制件", "Al-Wire", "wire_harness", 1.0, None, 0.10, None, 0, "无", None, "待估", "导电", "Y", "C-隐蔽不可见", "", None, None],
        [2, "线束对比", "ASSY-WIRE-CMP-01", "CMP-STAMP-50H", "50孔冲压板", 1, "自制件", "CRS-DC04", "stamping", 1.0, 1.5, 0.20, 50, 0, "无", None, "待估", "支撑", "N", "C-隐蔽不可见", "", None, 500000.0],
        [2, "线束对比", "ASSY-WIRE-CMP-01", "CMP-STAMP-200H", "200孔冲压板", 1, "自制件", "CRS-DC04", "stamping", 1.0, 1.5, 0.20, 200, 0, "无", None, "待估", "支撑", "N", "C-隐蔽不可见", "", None, None],
    ]
    xlsx = os.path.join(SPRINT2_DIR, "tc08_wire.xlsx")
    _write_workbook(xlsx, ctx, rows, extra_cols=["tooling_cost_cny"])
    _, _, p1 = _init_and_run_p0_p1("tc08_decouple", xlsx)
    by_no = {x["part_no"]: x for x in p1["lines"]}
    cu = by_no["CMP-WIRE-CU"]
    al = by_no["CMP-WIRE-AL"]
    assert abs(cu["proc_cost"] - al["proc_cost"]) < 1e-6, f"Cu与Al同重同工艺加工费应完全一致: {cu['proc_cost']} vs {al['proc_cost']}"
    assert cu["mat_cost"] > al["mat_cost"] * 2.0
    s50 = by_no["CMP-STAMP-50H"]
    s200 = by_no["CMP-STAMP-200H"]
    assert abs((s50["proc_cost"] - 1.0) - s200["proc_cost"]) < 1e-6, (
        f"50孔与200孔均应触达k_hole=0.45封顶，且50H含模具摊销1.0: {s50['proc_cost']} vs {s200['proc_cost']}"
    )
    print("  -> PASS (Cu-Wire/Al-Wire加工费完全解耦相等; hole_count=50/200受0.45封顶; 模具摊销1.0精确入账)")


def test_tc_fix_09_l1_anchor_biw_labels() -> None:
    print("[TC-FIX-09] COST_L1总价锚点差额与CBD拆项 + Case B BIW电泳分档 + 4层动态标签 ...")
    # 9A: COST_L1 anchor=1537 vs parts_sum=1400 -> ASSY-VARIANCE=137 + optional CBD split
    ctx = {
        "目标主研究对象": "L1闭合测试总成 (ASSY-L1C-01)",
        "VAVE研究边界层": "L1_FULL",
        "预估年产量 Q": 60000,
        "剩余生命周期 L": 5,
        "目标单件降本率": 0.10,
        "允许最长静态回收期": 18,
        "强制法规与冻结硬点": "硬点",
        "总成合同/目标总价": 1537.0,
    }
    rows = [
        [1, "L1闭合", "—", "ASSY-L1C-01", "L1闭合总成", 1, "总成工序", "", "assembly", None, None, None, None, 0, "", None, "总成锚点", "总成", "Y", "C-隐蔽不可见", "", None, None, None, None],
        [2, "L1闭合", "ASSY-L1C-01", "CMP-L1C-01", "分件1(含CBD分项)", 1, "自制件", "CRS-DC04", "stamping", 5.0, None, None, None, 0, "喷粉", 800.0, "CBD报价", "主件", "Y", "C-隐蔽不可见", "", None, 500.0, 220.0, 80.0],
        [2, "L1闭合", "ASSY-L1C-01", "CMP-L1C-02", "分件2(打包报价)", 1, "自制件", "CRS-DC04", "stamping", 3.0, None, None, None, 0, "电镀锌", 600.0, "ERP单价", "次件", "N", "C-隐蔽不可见", "", None, None, None, None],
    ]
    xlsx_l1 = os.path.join(SPRINT2_DIR, "tc09_l1.xlsx")
    _write_workbook(xlsx_l1, ctx, rows, extra_cols=["mat_cost_cny", "proc_cost_cny", "finish_cost_cny"])
    _, _, p1_l1 = _init_and_run_p0_p1("tc09_l1_var", xlsx_l1)
    by_no_l1 = {x["part_no"]: x for x in p1_l1["lines"]}
    var_row = by_no_l1["PROC-ASSY-L1C-01-ASSY-VARIANCE"]
    assert abs(var_row["est_index"] - 137.0) < 1e-4
    assert by_no_l1["CMP-L1C-01"]["finish_cost"] == 80.0
    assert "YS_L1_ANCHOR_VARIANCE_UNSPECIFIED" in p1_l1["yellow_signs"]
    assert "YS_ESTIMATED_COST_SPLIT" in p1_l1["yellow_signs"]

    # 9B: Case B (BIW Package Tray) -> explicit BIW_IMMERSION context 0.25x brings ED share well below 10%
    case_b_src = os.path.join(ROOT, "tests", "real_boms", "case_b_lwv_package_tray.xlsx")
    case_b_xlsx = os.path.join(SPRINT2_DIR, "tc09_case_b_biw.xlsx")
    wb_cb = openpyxl.load_workbook(case_b_src)
    ws_cb_ctx = wb_cb["项目上下文与商业约束卡"]
    ws_cb_ctx.cell(ws_cb_ctx.max_row + 1, 1, "涂装场景 (coating_context)")
    ws_cb_ctx.cell(ws_cb_ctx.max_row, 2, "BIW_IMMERSION")
    wb_cb.save(case_b_xlsx)
    _, _, p1_cb = _init_and_run_p0_p1("tc09_case_b", case_b_xlsx)
    assert p1_cb["coating_context"] == "BIW_IMMERSION" and abs(p1_cb["coating_context_factor"] - 0.25) < 1e-6
    ed_row = next(x for x in p1_cb["lines"] if x["part_no"].endswith("-ED"))
    assert ed_row["ci_share"] < 0.10, f"BIW电泳占比应回归<10%，实得 {ed_row['ci_share']:.2%}"

    # 9C: 4-layer BOM dynamic L2/L3 labels + HINGE generic + POWDER dedup
    ctx4 = dict(ctx, **{"目标主研究对象": "四层通用总成 (ASSY-HINGE-4L-01)", "总成合同/目标总价": None})
    rows4 = [
        [1, "四层", "—", "ASSY-HINGE-4L-01", "四层测试总成", 1, "总成工序", "", "assembly", None, None, None, None, 0, "喷粉", None, "待估", "主功能", "Y", "C-隐蔽不可见", "", None],
        [2, "四层", "ASSY-HINGE-4L-01", "SUB-4L-L2", "L2子组", 1, "子组件", "", "assembly", None, None, None, None, 0, "", None, "待估", "L2", "N", "C-隐蔽不可见", "", None],
        [3, "四层", "SUB-4L-L2", "SUB-4L-L3", "L3子组", 1, "子组件", "", "assembly", None, None, None, None, 0, "", None, "待估", "L3", "N", "C-隐蔽不可见", "", None],
        [4, "四层", "SUB-4L-L3", "CMP-4L-LEAF1", "L4冲压件", 1, "自制件", "CRS-DC04", "stamping", 0.4, 1.5, 0.2, 2, 0, "喷粉", None, "待估", "承载", "N", "C-隐蔽不可见", "", None],
    ]
    xlsx4 = os.path.join(SPRINT2_DIR, "tc09_4layer.xlsx")
    _write_workbook(xlsx4, ctx4, rows4)
    _, _, p1_4 = _init_and_run_p0_p1("tc09_4layer", xlsx4)
    by4 = {x["part_no"]: x for x in p1_4["lines"]}
    assert by4["PROC-SUB-4L-L2"]["category"] == "L2组装工序"
    assert by4["PROC-SUB-4L-L3"]["category"] == "L3组装工序"
    assert abs(by4["PROC-ASSY-HINGE-4L-01-ASSY"]["est_index"] - 4.50) < 1e-4, "已移除HINGE硬编码，统一用assy_eol_base=4.50"
    assert "PROC-ASSY-HINGE-4L-01-POWDER" in by4 and by4["CMP-4L-LEAF1"]["finish_cost"] == 0.0
    print("  -> PASS (L1锚点差额137/CBD拆项; Case B BIW电泳降至<10%; L2/L3动态标签、去HINGE特例与通用喷粉去重全通)")


def test_tc_fix_10_2layer_and_vi_guard() -> None:
    print("[TC-FIX-10] 2层BOM组件级诊断排行 & VI>5.0极端失配预警(QA-P2-10) ...")
    ctx = {
        "目标主研究对象": "2层高防护总成 (ASSY-2L-DIAG-01)",
        "VAVE研究边界层": "L1_FULL",
        "预估年产量 Q": 100000,
        "剩余生命周期 L": 5,
        "目标单件降本率": 0.10,
        "允许最长静态回收期": 18,
        "强制法规与冻结硬点": "防腐蚀",
        "总成合同/目标总价": None,
    }
    rows = [
        [1, "2层总成", "—", "ASSY-2L-DIAG-01", "2层测试总成", 1, "总成工序", "", "assembly", None, None, None, None, 0, "", None, "待估", "总成", "Y", "C-隐蔽不可见", "", None],
        [2, "2层总成", "ASSY-2L-DIAG-01", "CMP-2L-A", "重型钢壳(带微量三防漆)", 1, "自制件", "CRS-DC04", "stamping", 3.0, 2.0, 0.01, 2, 0, "三防漆", None, "待估", "主壳体", "Y", "C-隐蔽不可见", "", None],
        [2, "2层总成", "ASSY-2L-DIAG-01", "CMP-2L-B", "辅助塑料支架", 1, "自制件", "PA66-GF30", "injection", 0.8, None, 0.15, None, 0, "无", None, "待估", "支撑", "N", "C-隐蔽不可见", "", None],
        [2, "2层总成", "ASSY-2L-DIAG-01", "BOP-2L-CONN", "接插件", 1, "外购BOP", "", "bop_std", 0.05, None, None, None, 0, "无", None, "待估", "导通", "N", "C-隐蔽不可见", "", None],
    ]
    xlsx = os.path.join(SPRINT2_DIR, "tc10_2l.xlsx")
    _write_workbook(xlsx, ctx, rows)
    run_dir, _, p1 = _init_and_run_p0_p1("tc10_pass", xlsx)

    # First construct extreme VI > 5.0 by allocating ONLY tiny finish_cost (0.24) to F3(防护), base=0
    p2_bad = {
        "p2a": {
            "functions": [
                {"fn_id": "F-L1", "fn_name": "保障 + 2层总成运行", "l2_sub": "L1", "why_parent": "法规", "interface_flow": "—", "carrier_part_nos": ["ASSY-2L-DIAG-01"], "safety_reg_flag": "Y", "test1": "Y", "test2": "Y", "test3": "N", "is_high_level": True, "is_harmful": False},
                {"fn_id": "F1", "fn_name": "承载 + 钢壳支撑", "l2_sub": "L1", "why_parent": "F-L1", "interface_flow": "—", "carrier_part_nos": ["CMP-2L-A", "PROC-ASSY-2L-DIAG-01-ASSY"], "safety_reg_flag": "Y", "test1": "Y", "test2": "Y", "test3": "N"},
                {"fn_id": "F2", "fn_name": "导通 + 支架与接插定位", "l2_sub": "L1", "why_parent": "F1", "interface_flow": "—", "carrier_part_nos": ["CMP-2L-B", "BOP-2L-CONN"], "safety_reg_flag": "N", "test1": "N", "test2": "Y", "test3": "N"},
                {"fn_id": "F3", "fn_name": "防护 + 高安全密封耐蚀", "l2_sub": "L1", "why_parent": "F1", "interface_flow": "—", "carrier_part_nos": ["CMP-2L-A"], "safety_reg_flag": "Y", "test1": "N", "test2": "Y", "test3": "Y"},
            ],
            "interfaces": [],
        },
        "p2b": {
            "arbitration_logs": [],
            "experts": [
                {"role": "R1-RD", "round1_upper_triangle": [[0, 3, 2], [0, 0, 1], [0, 0, 0]], "upper_triangle": [[0, 3, 2], [0, 0, 1], [0, 0, 0]]},
                {"role": "R2-ME", "round1_upper_triangle": [[0, 3, 2], [0, 0, 1], [0, 0, 0]], "upper_triangle": [[0, 3, 2], [0, 0, 1], [0, 0, 0]]},
                {"role": "R3-QE", "round1_upper_triangle": [[0, 3, 1], [0, 0, 1], [0, 0, 0]], "upper_triangle": [[0, 3, 1], [0, 0, 1], [0, 0, 0]]},
                {"role": "R4-CE", "round1_upper_triangle": [[0, 3, 2], [0, 0, 2], [0, 0, 0]], "upper_triangle": [[0, 3, 2], [0, 0, 2], [0, 0, 0]]},
                {"role": "R5-Sales", "round1_upper_triangle": [[0, 3, 2], [0, 0, 1], [0, 0, 0]], "upper_triangle": [[0, 3, 2], [0, 0, 1], [0, 0, 0]]},
            ],
        },
        "p2c": {
            "allocations": [
                {"part_no": "CMP-2L-A", "rule": "RULE-2", "surface_fn": "F3", "base_weights": {"F1": 1.0}, "basis": "F3仅取表面三防漆"},
                {"part_no": "CMP-2L-B", "rule": "RULE-1", "weights": {"F2": 1.0}, "basis": "支架归F2"},
                {"part_no": "BOP-2L-CONN", "rule": "RULE-1", "weights": {"F2": 1.0}, "basis": "接插件归F2"},
                {"part_no": "PROC-ASSY-2L-DIAG-01-ASSY", "rule": "RULE-4", "weights": {"F1": 0.6, "F2": 0.4}, "basis": "EOL"},
            ]
        },
        "p2d": {
            "routing": [
                {"fn_id": "F1", "fn_name": "承载", "node_class": "基本", "why_parent": "FH", "p3_route": "P3-1", "fmea_s_chain": "S=9"},
                {"fn_id": "F2", "fn_name": "导通", "node_class": "辅助", "why_parent": "F1", "p3_route": "P3-4", "fmea_s_chain": "S=6"},
                {"fn_id": "F3", "fn_name": "防护", "node_class": "衍生", "why_parent": "F1", "p3_route": "P3-2", "fmea_s_chain": "S=9"},
            ]
        },
    }
    p2_in = os.path.join(run_dir, "P2", "_p2_input.json")
    os.makedirs(os.path.dirname(p2_in), exist_ok=True)
    with open(p2_in, "w", encoding="utf-8") as fp:
        json.dump(p2_bad, fp, ensure_ascii=False, indent=2)
    run_cmd([PY, P2_SCRIPT, "--run-dir", run_dir, "--p2-input", p2_in])
    # QA-P2-10 must BLOCK VI > 5.0!
    run_cmd([PY, QA_SCRIPT, "--phase", "P2", "--run-dir", run_dir], expect_rc=2)
    with open(os.path.join(run_dir, "P2", "gate_report.json"), "r", encoding="utf-8") as fp:
        g2 = json.load(fp)
    assert next(a for a in g2["assertions"] if a["id"] == "QA-P2-10")["status"] == "FAIL"

    # Fix: assign substrate protection overlay weight base_weights={"F1": 0.70, "F3": 0.30} (<1.0, legal!)
    p2_bad["p2c"]["allocations"][0]["base_weights"] = {"F1": 0.70, "F3": 0.30}
    p2_bad["p2c"]["allocations"][0]["basis"] = "F3=表面漆+30%壳体结构防侵入叠加"
    p2c = _run_p2_and_qa(run_dir, p2_bad)
    assert p2c["diagnosis_granularity"] == "L2_COMPONENT_LEAF"
    assert len(p2c["l2_diagnosis"]) == len(p1["lines"]) and abs(p2c["l2_ci_sum"] - 1.0) < 1e-6
    print("  -> PASS (VI>5.0触发QA-P2-10拦截; 基体叠加权重修正后回归正常; 2层BOM输出逐件诊断排行)")


def test_tc_fix_11_p2_gates_and_quota() -> None:
    print("[TC-FIX-11] ORG-01 跨表安全核验 / P2b学科配额 / 首轮仲裁缺失 / P2c漏重 / P2d环路 ...")
    xlsx = os.path.join(SPRINT2_DIR, "tc11_base.xlsx")
    _build_3layer_clean_base_xlsx(xlsx)
    base_dir, _, p1 = _init_and_run_p0_p1("tc11_base", xlsx)
    p2_ok, _ = _build_3layer_clean_payloads(p1)

    # 11A: ORG-01 cross-table safety downgrade (CMP-FLUID-BODY-01 has safety=Y in P1, F1 marked N in P2a)
    t11a = os.path.join(SPRINT2_DIR, "tc11a_org01")
    shutil.copytree(base_dir, t11a)
    _sync_cloned_gates(t11a, "tc11a_org01", ("P0", "P1"))
    p2_a = json.loads(json.dumps(p2_ok))
    p2_a["p2a"]["functions"][1]["safety_reg_flag"] = "N"
    p2a_in = os.path.join(t11a, "P2", "_p2_input.json")
    os.makedirs(os.path.dirname(p2a_in), exist_ok=True)
    with open(p2a_in, "w", encoding="utf-8") as fp:
        json.dump(p2_a, fp, ensure_ascii=False, indent=2)
    run_cmd([PY, P2_SCRIPT, "--run-dir", t11a, "--p2-input", p2a_in], expect_rc=2)
    run_cmd([PY, QA_SCRIPT, "--phase", "P2", "--run-dir", t11a], expect_rc=2)
    with open(os.path.join(t11a, "P2", "gate_report.json"), "r", encoding="utf-8") as fp:
        assert next(a for a in json.load(fp)["assertions"] if a["id"] == "QA-P2-11")["status"] == "FAIL"

    # 11B: P2b 3 experts in RD -> P2B_DISCIPLINE_QUOTA_VIOLATION
    p2_b = json.loads(json.dumps(p2_ok))
    for i in (1, 2):
        p2_b["p2b"]["experts"][i]["role"] = f"R1-研发({i+1})"
    p2b_in = os.path.join(base_dir, "P2", "_p2_bad_quota.json")
    os.makedirs(os.path.dirname(p2b_in), exist_ok=True)
    with open(p2b_in, "w", encoding="utf-8") as fp:
        json.dump(p2_b, fp, ensure_ascii=False, indent=2)
    pr_b = run_cmd([PY, P2_SCRIPT, "--run-dir", base_dir, "--p2-input", p2b_in], expect_rc=2)
    assert "P2B_DISCIPLINE_QUOTA_VIOLATION" in pr_b.stdout

    # 11C: Round 1 range>=3 missing arbitration_logs -> P2B_ARBITRATION_LOG_MISSING
    p2_c = json.loads(json.dumps(p2_ok))
    p2_c["p2b"]["arbitration_logs"] = []
    p2c_in = os.path.join(base_dir, "P2", "_p2_bad_arb.json")
    with open(p2c_in, "w", encoding="utf-8") as fp:
        json.dump(p2_c, fp, ensure_ascii=False, indent=2)
    pr_c = run_cmd([PY, P2_SCRIPT, "--run-dir", base_dir, "--p2-input", p2c_in], expect_rc=2)
    assert "P2B_ARBITRATION_LOG_MISSING" in pr_c.stdout

    # 11D: P2c missing allocation -> blocked
    p2_d = json.loads(json.dumps(p2_ok))
    p2_d["p2c"]["allocations"].pop()
    p2d_in = os.path.join(base_dir, "P2", "_p2_bad_alloc.json")
    with open(p2d_in, "w", encoding="utf-8") as fp:
        json.dump(p2_d, fp, ensure_ascii=False, indent=2)
    pr_d = run_cmd([PY, P2_SCRIPT, "--run-dir", base_dir, "--p2-input", p2d_in], expect_rc=2)
    assert "P2C_MISSING_ALLOCATION" in pr_d.stdout

    # 11E: P2d cycle -> P2D_FAST_CYCLE
    p2_e = json.loads(json.dumps(p2_ok))
    p2_e["p2d"]["routing"][0]["why_parent"] = "F2"
    p2_e["p2d"]["routing"][1]["why_parent"] = "F1"
    p2e_in = os.path.join(base_dir, "P2", "_p2_bad_dag.json")
    with open(p2e_in, "w", encoding="utf-8") as fp:
        json.dump(p2_e, fp, ensure_ascii=False, indent=2)
    pr_e = run_cmd([PY, P2_SCRIPT, "--run-dir", base_dir, "--p2-input", p2e_in], expect_rc=2)
    assert "P2D_FAST_CYCLE" in pr_e.stdout
    print("  -> PASS (ORG-01跨表安全降级, 3名同域专家, 缺仲裁记录, P2c漏分配, P2d环路均100%精准拦截)")


def test_tc_fix_12_to_16_p2_and_p3_suite() -> None:
    print("[TC-FIX-12 ~ TC-FIX-16] 构建清洁3层生产全链路基线并验证全部 P2/P3 血缘与对抗测试 ...")
    xlsx = os.path.join(SPRINT2_DIR, "clean_3layer.xlsx")
    _build_3layer_clean_base_xlsx(xlsx)
    base_dir, _, p1 = _init_and_run_p0_p1("clean_3layer_pass", xlsx)
    p2_ok, p3_ok = _build_3layer_clean_payloads(p1)
    p2c = _run_p2_and_qa(base_dir, p2_ok)
    p36 = _run_p3_and_qa(base_dir, p3_ok)
    assert p36["total_ideas"] == 7

    # Check TC-FIX-16C: Worth calibration present & exact cost_gap = ci_nec - worth_share
    f1_diag = next(d for d in p2c["function_diagnosis"] if d["fn_id"] == "F1")
    assert abs(f1_diag["cost_gap"] - round(f1_diag["ci_nec"] - 0.22, 8)) < 1e-6

    # TC-FIX-16A: RULE-2 self-loop (surface_fn == base_fn, w=1.0) -> RULE2_SELF_LOOP_ERROR
    p2_loop = json.loads(json.dumps(p2_ok))
    p2_loop["p2c"]["allocations"][1] = {"part_no": "CMP-FLUID-BRKT-01", "rule": "RULE-2", "surface_fn": "F2", "base_weights": {"F2": 1.0}, "basis": "自循环测试"}
    lp_in = os.path.join(base_dir, "P2", "_p2_selfloop.json")
    with open(lp_in, "w", encoding="utf-8") as fp:
        json.dump(p2_loop, fp, ensure_ascii=False, indent=2)
    pr16a = run_cmd([PY, P2_SCRIPT, "--run-dir", base_dir, "--p2-input", lp_in], expect_rc=2)
    assert "RULE2_SELF_LOOP_ERROR" in pr16a.stdout

    # TC-FIX-16B: P2b missing round1_upper_triangle is hard-blocked (P2B_ROUND1_MATRIX_MISSING) under V3-T03
    t16b = os.path.join(SPRINT2_DIR, "tc16b_consensus")
    shutil.copytree(base_dir, t16b)
    _sync_cloned_gates(t16b, "tc16b_consensus", ("P0", "P1"))
    p2_no_r1 = json.loads(json.dumps(p2_ok))
    for ex in p2_no_r1["p2b"]["experts"]:
        ex.pop("round1_upper_triangle", None)
    in16b = os.path.join(t16b, "P2", "_p2_no_r1.json")
    os.makedirs(os.path.dirname(in16b), exist_ok=True)
    with open(in16b, "w", encoding="utf-8") as fp:
        json.dump(p2_no_r1, fp, ensure_ascii=False, indent=2)
    pr16b = run_cmd([PY, P2_SCRIPT, "--run-dir", t16b, "--p2-input", in16b], expect_rc=2)
    assert "P2B_ROUND1_MATRIX_MISSING" in pr16b.stdout
    print("  -> [TC-FIX-16] PASS (RULE-2自循环拦阻, 缺首轮打分硬阻断, Worth标定精确算得cost_gap)")

    # TC-FIX-12: Missing lineage -> UNGROUNDED_IDEA; PROTECT without functional_equivalence_proof -> PROTECT_VIOLATION
    p3_ungr = json.loads(json.dumps(p3_ok))
    p3_ungr["pages"]["P3-1"]["ideas"][0].pop("fast_route_ref")
    in12a = os.path.join(base_dir, "P3", "_p3_ungr.json")
    with open(in12a, "w", encoding="utf-8") as fp:
        json.dump(p3_ungr, fp, ensure_ascii=False, indent=2)
    pr12a = run_cmd([PY, P3_SCRIPT, "--run-dir", base_dir, "--p3-input", in12a], expect_rc=2)
    assert "UNGROUNDED_IDEA" in pr12a.stdout

    p3_prot = json.loads(json.dumps(p3_ok))
    p3_prot["pages"]["P3-1"]["ideas"][1].pop("functional_equivalence_proof")
    in12b = os.path.join(base_dir, "P3", "_p3_prot.json")
    with open(in12b, "w", encoding="utf-8") as fp:
        json.dump(p3_prot, fp, ensure_ascii=False, indent=2)
    pr12b = run_cmd([PY, P3_SCRIPT, "--run-dir", base_dir, "--p3-input", in12b], expect_rc=2)
    assert "PROTECT_VIOLATION" in pr12b.stdout
    print("  -> [TC-FIX-12] PASS (缺血缘报UNGROUNDED_IDEA; PROTECT缺等效证明报PROTECT_VIOLATION)")

    # TC-FIX-13: Slogan reasoning_matrix & wrong TRIZ principle blocked; Valid APPLICABILITY_WAIVER passes P3 + QA-P3
    p3_slog = json.loads(json.dumps(p3_ok))
    p3_slog["pages"]["P3-1"]["reasoning_matrix"] = ["口号一句"]
    in13a = os.path.join(base_dir, "P3", "_p3_slog.json")
    with open(in13a, "w", encoding="utf-8") as fp:
        json.dump(p3_slog, fp, ensure_ascii=False, indent=2)
    pr13a = run_cmd([PY, P3_SCRIPT, "--run-dir", base_dir, "--p3-input", in13a], expect_rc=2)
    assert "REASONING_SCHEMA_VIOLATION" in pr13a.stdout

    p3_triz_bad = json.loads(json.dumps(p3_ok))
    p3_triz_bad["pages"]["P3-2"]["reasoning_matrix"][1]["inventive_principle_no_and_name"] = "#1 合并原理"
    in13b = os.path.join(base_dir, "P3", "_p3_triz_bad.json")
    with open(in13b, "w", encoding="utf-8") as fp:
        json.dump(p3_triz_bad, fp, ensure_ascii=False, indent=2)
    pr13b = run_cmd([PY, P3_SCRIPT, "--run-dir", base_dir, "--p3-input", in13b], expect_rc=2)
    assert "REASONING_SCHEMA_VIOLATION" in pr13b.stdout

    # Valid APPLICABILITY_WAIVER on P3-3 (zero filler, only 4 active pages) -> PASS!
    t13w = os.path.join(SPRINT2_DIR, "tc13_waiver")
    shutil.copytree(base_dir, t13w)
    _sync_cloned_gates(t13w, "tc13_waiver", ("P0", "P1", "P2"))
    p3_waiv = json.loads(json.dumps(p3_ok))
    p3_waiv["pages"]["P3-3"] = {
        "status": "WAIVED",
        "waiver_reason": "未取得竞品泵阀总成拆解台账且F4已在P3-2完成TRIZ密封优化",
        "checked_against_fast_nodes": ["F4"],
        "method_name": "P3-3 竞品拆解对标",
        "ideas": [],
    }
    p36_w = _run_p3_and_qa(t13w, p3_waiv)
    assert p36_w["waived_pages"][0]["page_code"] == "P3-3" and p36_w["total_ideas"] == 6
    print("  -> [TC-FIX-13] PASS (口号式reasoning_matrix与错误TRIZ #1合并拦阻; 合法APPLICABILITY_WAIVER零灌水通过)")

    # TC-FIX-14: Phantom features (IDEA-DFMA-E3 fabric strip, finish="无" remove coating, weld=0 remove weld, BOP microcellular) + CALC inflate
    phantom_cases = [
        ("fabric_e3", "CMP-FLUID-BUSBAR-01", "F3", "LV-B", "F3 -> P3-5 镀银切镀锡", "MPS-R1", "P3-5", "finish=局部镀银; material=CuSn6", "取消C区多余彩色织物包覆装饰标识段"),
        ("no_finish", "CMP-FLUID-BODY-01", "F1", "PROTECT", "F1 -> P3-1 仅提良率", "FP-R2", "P3-1", "process=die_casting; material=Al-ADC12", "取消压铸件电泳涂装工序"),
        ("no_weld", "CMP-FLUID-BRKT-01", "F2", "LV-B", "F2/H1 -> P3-1一体压铸裁剪", "FP-R1", "P3-1", "process=stamping; material=CRS-DC04", "减少焊点20处降低点焊成本"),
        ("bop_mucell", "BOP-FLUID-MOTOR-01", "F1", "PROTECT", "F1 -> P3-1 仅提良率", "FP-R2", "P3-1", "process=bop_std", "外购电机采用塑料微发泡MuCell减薄注塑"),
    ]
    for tag, pno, fn_id, ch, fref, rid, pg_c, anc, desc in phantom_cases:
        p3_ph = json.loads(json.dumps(p3_ok))
        p3_ph["pages"][pg_c]["ideas"][0].update({
            "target_part_nos": [pno],
            "target_fn_ids": [fn_id],
            "source_p2_channel": ch,
            "fast_route_ref": fref,
            "derived_from_reasoning_id": rid,
            "bom_feature_anchor": anc,
            "description": desc,
            "action_type": "process_efficiency",
            "functional_equivalence_proof": "测试占位",
            "estimated_saving_pct": round(0.1 * next(x["ci_share"] for x in p1["lines"] if x["part_no"] == pno), 4),
            "saving_derivation": f"CALC:0.1*CI({pno})",
        })
        ph_in = os.path.join(base_dir, "P3", f"_p3_ph_{tag}.json")
        with open(ph_in, "w", encoding="utf-8") as fp:
            json.dump(p3_ph, fp, ensure_ascii=False, indent=2)
        pr_ph = run_cmd([PY, P3_SCRIPT, "--run-dir", base_dir, "--p3-input", ph_in], expect_rc=2)
        assert "PHANTOM_FEATURE" in pr_ph.stdout, f"{tag} expected PHANTOM_FEATURE, got: {pr_ph.stdout}"
    # Verify B/C fields preserved
    assert p36["ideas"][0]["tooling_b_cny"] == 60000 and p36["ideas"][0]["validation_c_cny"] == 25000
    print("  -> [TC-FIX-14] PASS (织物装饰段/无涂装砍电泳/0焊点砍焊点/纯BOP微发泡4类幻觉特征100%拦截; B/C字段结构化留存)")

    # TC-FIX-15: Padding unrelated F5(Logo) onto BUSBAR, missing offsetting_cost_risk, REJECT-TEST in prod, multiplicative decay 60%+60%=84%
    p3_pad = json.loads(json.dumps(p3_ok))
    p3_pad["pages"]["P3-5"]["ideas"][0]["target_fn_ids"] = ["F3", "F5"]
    pad_in = os.path.join(base_dir, "P3", "_p3_pad.json")
    with open(pad_in, "w", encoding="utf-8") as fp:
        json.dump(p3_pad, fp, ensure_ascii=False, indent=2)
    pr15a = run_cmd([PY, P3_SCRIPT, "--run-dir", base_dir, "--p3-input", pad_in], expect_rc=2)
    assert "TARGET_PART_MISMATCH" in pr15a.stdout

    p3_risk = json.loads(json.dumps(p3_ok))
    p3_risk["pages"]["P3-5"]["ideas"][0].pop("offsetting_cost_risk")
    r_in = os.path.join(base_dir, "P3", "_p3_norisk.json")
    with open(r_in, "w", encoding="utf-8") as fp:
        json.dump(p3_risk, fp, ensure_ascii=False, indent=2)
    pr15b = run_cmd([PY, P3_SCRIPT, "--run-dir", base_dir, "--p3-input", r_in], expect_rc=2)
    assert "MISSING_OFFSETTING_RISK" in pr15b.stdout

    p3_dum = json.loads(json.dumps(p3_ok))
    p3_dum["pages"]["P3-5"]["ideas"][0]["overlap_cluster_id"] = "REJECT-TEST"
    d_in = os.path.join(base_dir, "P3", "_p3_dummy.json")
    with open(d_in, "w", encoding="utf-8") as fp:
        json.dump(p3_dum, fp, ensure_ascii=False, indent=2)
    pr15c = run_cmd([PY, P3_SCRIPT, "--run-dir", base_dir, "--p3-input", d_in], expect_rc=2)
    assert "PRODUCTION_DUMMY_FIXTURE_BLOCKED" in pr15c.stdout

    # Multiplicative decay check: 2 standalone ideas on same part each saving 60% of part -> net = 84% (not 120%)
    ci_b = next(x["ci_share"] for x in p1["lines"] if x["part_no"] == "CMP-FLUID-BRKT-01")
    mult_res = compute_multiplicative_part_savings(
        [
            {"idea_id": "M1", "target_part_nos": ["CMP-FLUID-BRKT-01"], "estimated_saving_pct": 0.60 * ci_b, "overlap_cluster_id": "CLUSTER-M1"},
            {"idea_id": "M2", "target_part_nos": ["CMP-FLUID-BRKT-01"], "estimated_saving_pct": 0.60 * ci_b, "overlap_cluster_id": "CLUSTER-M2"},
        ],
        p1,
        json.load(open(os.path.join(base_dir, "P0", "input_snapshot.json"), "r", encoding="utf-8")),
    )
    assert len(mult_res) == 1
    assert abs(mult_res[0]["linear_part_saving_pct"] - 1.20) < 1e-6
    assert abs(mult_res[0]["net_part_saving_pct"] - 0.84) < 1e-6, mult_res
    print("  -> [TC-FIX-15] PASS (铜排挂Logo蹭靶点拦截, 缺对冲风险拦截, 生产废案拦截, 同件60%+60%乘法衰减=84%)")


def test_immutable_baselines_sha256() -> None:
    print("[BASELINE SHA-256] 校验 7 项不可变原始基准资产零改动 ...")
    with open(os.path.join(ROOT, ".agents", "skills", "vave-qa-gatekeeper", "references", "baseline_hashes.json"), "r", encoding="utf-8") as fp:
        orig_hashes = json.load(fp)
    checked = 0
    for rel_path, expected_hash in orig_hashes.items():
        if rel_path.startswith("SOPs\\") or rel_path.startswith("SOPs/"):
            continue
        abs_p = os.path.join(ROOT, rel_path.replace("\\", os.sep).replace("/", os.sep))
        with open(abs_p, "rb") as fp:
            actual_hash = hashlib.sha256(fp.read()).hexdigest()
        assert actual_hash == expected_hash, f"不可变原始基准文件被修改: {rel_path}"
        checked += 1
    print(f"  -> PASS ({checked} 项不可变原始基准资产 SHA-256 100% 零改动)")


def main() -> int:
    shutil.rmtree(SPRINT2_DIR, ignore_errors=True)
    os.makedirs(SPRINT2_DIR, exist_ok=True)
    test_tc_fix_05_mixed_quote()
    test_tc_fix_06_multi_assy_isolation()
    test_tc_fix_07_bop_boundary_and_host()
    test_tc_fix_08_decoupled_proc_cost()
    test_tc_fix_09_l1_anchor_biw_labels()
    test_tc_fix_10_2layer_and_vi_guard()
    test_tc_fix_11_p2_gates_and_quota()
    test_tc_fix_12_to_16_p2_and_p3_suite()
    test_immutable_baselines_sha256()
    print("\nALL SPRINT 2 REGRESSION & ADVERSARIAL TESTS (TC-FIX-05 ~ TC-FIX-16) PASSED!")
    return 0


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
