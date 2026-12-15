# -*- coding: utf-8 -*-
"""
Sprint 4 全面回归单测与独立 QA 防逃逸测试集：
- AST 零耦合审计：qa_gate_runner.py / qa_independent_specs.py 严禁导入 P0~P5 业务脚本
- 现代合规重跑 TC-FIX-01 ~ TC-FIX-04（使用独立清洗治具 ASSY-S4-THERM-01）
- TC-FIX-21 Sprint 4 硬修复：空/残缺 artifact_hashes 阻断、P0 & init 入口隔离、同域仿制特征词抓包、
  QA-P0-06、QA-P1-09、QA-P2-06 CAD 体积证据锚点、QA-P4-12 .md 篡改拦截
- TC-FIX-22：P2~P5 输入 JSON Scaffold 生成与 validate-input 校验闭环、7 Skill 合规与 8 基线锁校验
"""

from __future__ import annotations

import ast
import copy
import json
import os
import shutil
import subprocess
import sys
from typing import Any, Dict, List, Optional

import openpyxl

ROOT_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", "..", ".."))
SKILLS_DIR = os.path.join(ROOT_DIR, ".agents", "skills")
QA_SCRIPTS_DIR = os.path.dirname(os.path.abspath(__file__))
ORCH_SCRIPTS_DIR = os.path.join(SKILLS_DIR, "vave-proposal-maker", "scripts")
P0_P1_SCRIPTS_DIR = os.path.join(SKILLS_DIR, "vave-p0-p1-intake-cost", "scripts")
P2_SCRIPTS_DIR = os.path.join(SKILLS_DIR, "vave-p2-function-fast", "scripts")
P3_SCRIPTS_DIR = os.path.join(SKILLS_DIR, "vave-p3-innovation", "scripts")
P4_SCRIPTS_DIR = os.path.join(SKILLS_DIR, "vave-p4-eval-fmea", "scripts")
P5_SCRIPTS_DIR = os.path.join(SKILLS_DIR, "vave-p5-roi-decision", "scripts")

for _d in (QA_SCRIPTS_DIR,):
    if _d not in sys.path:
        sys.path.insert(0, _d)

from contamination_guard import scan_contamination, verify_upstream_gate_integrity  # noqa: E402
from qa_independent_specs import (  # noqa: E402
    qa_expected_cost_score_band,
    qa_official_aiag_vda_ap,
    qa_safety_policy_gate,
    validate_phase_input_schema,
)
import run_smoke_tests  # noqa: E402


TEST_ROOT = os.path.join(ROOT_DIR, "outputs", "audit_trail", "_sprint4_tests")


def _run_py(script_path: str, args: List[str], expect_ok: bool = True) -> subprocess.CompletedProcess:
    proc = subprocess.run(
        [sys.executable, script_path] + args,
        cwd=ROOT_DIR,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    if expect_ok and proc.returncode != 0:
        raise AssertionError(
            f"命令预期成功但失败 (RC={proc.returncode}): {os.path.basename(script_path)} {' '.join(args)}\n"
            f"STDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
        )
    if not expect_ok and proc.returncode == 0:
        raise AssertionError(
            f"命令预期失败/阻断但返回 RC=0: {os.path.basename(script_path)} {' '.join(args)}\n"
            f"STDOUT:\n{proc.stdout}"
        )
    return proc


def _load_json(path: str) -> Any:
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def _dump_json(path: str, data: Any) -> None:
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def _build_clean_thermal_xlsx(xlsx_path: str) -> None:
    """构建完全独立的冷却水阀总成 BOM (ASSY-S4-THERM-01)，与历史门锁/悬架/衣帽架零重叠。"""
    os.makedirs(os.path.dirname(xlsx_path), exist_ok=True)
    wb = openpyxl.Workbook()

    ws_ctx = wb.active
    ws_ctx.title = "项目上下文与商业约束卡"
    ctx_rows = [
        ("参数项", "填报值", "说明"),
        ("目标主研究对象", "ASSY-S4-THERM-01 电子冷却水阀总成", "热管理冷却水阀总成"),
        ("VAVE研究边界层", "L1_FULL", "全总成分析边界"),
        ("预估年产量 Q", 120000, "年产量12万套"),
        ("剩余生命周期 L", 3, "剩余生命周期3年"),
        ("目标单件降本率", 0.08, "8%目标降本"),
        ("允许最长静态回收期", 12, "最长回收期12个月"),
        ("强制法规与冻结硬点", "水阀进出水法兰口距及12V接插件端子定义冻结", "接口硬点冻结"),
        ("host_home_post", "RD", "研发主导"),
    ]
    for r in ctx_rows:
        ws_ctx.append(list(r))

    ws_bom = wb.create_sheet("RD-BOM输入表")
    headers = [
        "bom_level", "module", "parent_part_no", "part_no", "part_name",
        "qty_per_parent", "make_or_buy", "material_grade", "process_family",
        "unit_net_wt_kg", "thickness_mm", "surface_area_m2", "hole_count",
        "weld_count", "finish_intent", "unit_cost_cny", "cost_source",
        "function_hint", "safety_reg_flag", "visibility_zone", "note",
    ]
    ws_bom.append(headers)
    rows = [
        [1, "冷却水阀", "—", "ASSY-S4-THERM-01", "电子冷却水阀总成", 1, "总成工序", "", "assembly", None, None, None, 0, 0, "无", None, "", "保障热管理冷却液流量分配", "Y", "C-隐蔽不可见", ""],
        [2, "冷却水阀", "ASSY-S4-THERM-01", "SUB-THERM-VALVE", "阀体流道分总成", 2, "子组件", "", "assembly", None, None, None, 0, 0, "无", None, "", "控制多通道水路分配", "Y", "C-隐蔽不可见", "双联对称阀体"],
        [3, "冷却水阀", "SUB-THERM-VALVE", "CMP-THERM-HSG", "铝合金压铸阀体壳体", 1, "自制件", "Al-ADC12", "die_casting", 0.320, 3.0, 0.055, 4, 0, "无", None, "", "承受冷却液压力并散热", "Y", "B-偶见", "含法兰硬点"],
        [3, "冷却水阀", "SUB-THERM-VALVE", "CMP-THERM-ROTOR", "导流分水转子", 3, "自制件", "PA66-GF30", "injection", 0.060, 2.5, 0.025, 2, 0, "无", None, "", "按角度分配冷却液流道", "N", "C-隐蔽不可见", "cum_qty=2x3=6"],
        [3, "冷却水阀", "SUB-THERM-VALVE", "CMP-THERM-SEAL", "端面三元乙丙密封圈", 2, "自制件", "EPDM", "molding", 0.060, 2.0, 0.015, 0, 0, "无", None, "", "防止冷却液外漏失效", "Y", "C-隐蔽不可见", "防泄漏密封"],
        [2, "冷却水阀", "ASSY-S4-THERM-01", "SUB-THERM-ACT", "伺服驱动执行器分总成", 1, "子组件", "", "assembly", None, None, None, 0, 0, "无", None, "", "驱动阀芯旋转定位", "N", "C-隐蔽不可见", ""],
        [3, "冷却水阀", "SUB-THERM-ACT", "BOP-THERM-ACTUATOR", "伺服步进执行电机单元", 1, "外购BOP", "", "bop_std", None, None, None, 0, 0, "无", None, "", "提供旋转驱动力矩", "N", "C-隐蔽不可见", "外购标准执行器"],
    ]
    for r in rows:
        ws_bom.append(r)

    wb.save(xlsx_path)


def _build_clean_p2_payload() -> Dict[str, Any]:
    return {
        "p2a": {
            "functions": [
                {
                    "fn_id": "F-L1",
                    "fn_name": "保障 + 动力总成冷却液安全循环",
                    "l2_sub": "L1总成",
                    "why_parent": "整车热管理与防开锅安全边界",
                    "interface_flow": "水泵出口 <-> 散热器/电驱回路",
                    "carrier_part_nos": ["ASSY-S4-THERM-01", "PROC-ASSY-S4-THERM-01-ASSY"],
                    "safety_reg_flag": "Y",
                    "test1": "Y", "test2": "Y", "test3": "N",
                    "is_high_level": True, "is_harmful": False,
                    "evidence_source": "INPUT:RD-BOM输入表!R2",
                },
                {
                    "fn_id": "F1",
                    "fn_name": "承压并散热 + 冷却介质密封腔体",
                    "l2_sub": "SUB-THERM-VALVE",
                    "why_parent": "F-L1",
                    "interface_flow": "冷却液内压 -> 压铸壳体壁厚与法兰",
                    "carrier_part_nos": ["CMP-THERM-HSG", "PROC-SUB-THERM-VALVE"],
                    "safety_reg_flag": "Y",
                    "test1": "Y", "test2": "Y", "test3": "N",
                    "evidence_source": "INPUT:RD-BOM输入表!R4",
                },
                {
                    "fn_id": "F2",
                    "fn_name": "导流并分流 + 冷却液多通向配比",
                    "l2_sub": "SUB-THERM-VALVE",
                    "why_parent": "F-L1",
                    "interface_flow": "主腔体 -> 多路分水转子通道",
                    "carrier_part_nos": ["CMP-THERM-ROTOR"],
                    "safety_reg_flag": "N",
                    "test1": "N", "test2": "Y", "test3": "N",
                    "evidence_source": "INPUT:RD-BOM输入表!R5",
                },
                {
                    "fn_id": "F3",
                    "fn_name": "密封 + 高压冷却液防渗漏边界",
                    "l2_sub": "SUB-THERM-VALVE",
                    "why_parent": "F-L1",
                    "interface_flow": "转子配合面 -> EPDM 密封圈",
                    "carrier_part_nos": ["CMP-THERM-SEAL"],
                    "safety_reg_flag": "Y",
                    "test1": "Y", "test2": "Y", "test3": "N",
                    "evidence_source": "INPUT:RD-BOM输入表!R6",
                },
                {
                    "fn_id": "F4",
                    "fn_name": "驱动 + 阀芯精确旋转定位力矩",
                    "l2_sub": "SUB-THERM-ACT",
                    "why_parent": "F-L1",
                    "interface_flow": "ECU PWM指令 -> 步进执行电机",
                    "carrier_part_nos": ["BOP-THERM-ACTUATOR", "PROC-SUB-THERM-ACT"],
                    "safety_reg_flag": "N",
                    "test1": "N", "test2": "Y", "test3": "N",
                    "evidence_source": "INPUT:RD-BOM输入表!R8",
                },
                {
                    "fn_id": "H1",
                    "fn_name": "引发 + 壳体浇道流道余量与后处理耗时",
                    "l2_sub": "SUB-THERM-VALVE",
                    "why_parent": "F1",
                    "interface_flow": "铝合金压铸溢流余量与毛刺切除过剩",
                    "carrier_part_nos": ["CMP-THERM-HSG"],
                    "safety_reg_flag": "N",
                    "test1": "N", "test2": "N", "test3": "Y",
                    "is_harmful": True,
                    "evidence_source": "INPUT:RD-BOM输入表!R4",
                },
            ],
            "interfaces": [
                {"id": "IF-T1", "flow": "HSG <-> SEAL", "type": "静态密封压力流", "risk": "密封槽尺寸链受热变形影响"},
                {"id": "IF-T2", "flow": "ACTUATOR -> ROTOR", "type": "轴系扭矩传动流", "risk": "多转子流阻摩擦损耗"},
            ],
        },
        "p2b": {
            "arbitration_logs": [
                {"pair": "F1 vs F2", "round1_values": [3, 3, 4, 3, 2], "range": 2, "resolution": "承压结构件显著优于内腔分水转子，极差<=2"},
            ],
            "experts": [
                {"role": "R1-研发(RD)", "criteria": "高压耐爆破与热冲击稳定性", "round1_upper_triangle": [[0, 3, 2, 3], [0, 0, 1, 2], [0, 0, 0, 3], [0, 0, 0, 0]], "upper_triangle": [[0, 3, 2, 3], [0, 0, 1, 2], [0, 0, 0, 3], [0, 0, 0, 0]]},
                {"role": "R2-工艺(ME/IE)", "criteria": "压铸壁厚及密封槽CPK保障难度", "round1_upper_triangle": [[0, 3, 2, 3], [0, 0, 1, 2], [0, 0, 0, 3], [0, 0, 0, 0]], "upper_triangle": [[0, 3, 2, 3], [0, 0, 1, 2], [0, 0, 0, 3], [0, 0, 0, 0]]},
                {"role": "R3-质法(QE/Reg)", "criteria": "爆裂漏液导致整车过热S=9安全风险", "round1_upper_triangle": [[0, 4, 2, 3], [0, 0, 1, 2], [0, 0, 0, 3], [0, 0, 0, 0]], "upper_triangle": [[0, 4, 2, 3], [0, 0, 1, 2], [0, 0, 0, 3], [0, 0, 0, 0]]},
                {"role": "R4-成本(CE)", "criteria": "BOM成本集约度与表面工序冗余", "round1_upper_triangle": [[0, 3, 2, 3], [0, 0, 1, 2], [0, 0, 0, 2], [0, 0, 0, 0]], "upper_triangle": [[0, 3, 2, 3], [0, 0, 1, 2], [0, 0, 0, 2], [0, 0, 0, 0]]},
                {"role": "R5-销售(Sales)", "criteria": "冬季采暖响应速度与NVH噪音", "round1_upper_triangle": [[0, 2, 2, 2], [0, 0, 1, 2], [0, 0, 0, 2], [0, 0, 0, 0]], "upper_triangle": [[0, 2, 2, 2], [0, 0, 1, 2], [0, 0, 0, 2], [0, 0, 0, 0]]},
            ],
        },
        "p2c": {
            "function_worth": {
                "F1": {"worth_share": 0.35, "worth_basis": "Al-ADC12壳体承压最低材料基线"},
                "F2": {"worth_share": 0.25, "worth_basis": "PA66注塑转子双腔流道成本"},
                "F3": {"worth_share": 0.20, "worth_basis": "标准EPDM静密封基线"},
                "F4": {"worth_share": 0.20, "worth_basis": "外购执行器控制基线"},
            },
            "allocations": [
                {"part_no": "CMP-THERM-HSG", "rule": "RULE-1", "weights": {"F1": 1.0}, "basis": "唯一承担高压腔体与法兰硬点承载"},
                {
                    "part_no": "CMP-THERM-ROTOR", "rule": "RULE-3", "weights": {"F2": 0.70, "F4": 0.30},
                    "has_cad_volume_proof": True,
                    "cad_volume_proof_ref": "INPUT:RD-BOM输入表!R5",
                    "basis": "按CAD体积比分摊流道配比与传动配合功能",
                },
                {"part_no": "CMP-THERM-SEAL", "rule": "RULE-1", "weights": {"F3": 1.0}, "basis": "单一密封防漏功能件"},
                {"part_no": "BOP-THERM-ACTUATOR", "rule": "RULE-1", "weights": {"F4": 1.0}, "basis": "标准外购步进执行器"},
                {"part_no": "PROC-SUB-THERM-VALVE", "rule": "RULE-4", "weights": {"F1": 0.5, "F2": 0.3, "F3": 0.2}, "basis": "阀体分总成装配工序按子零件功能比重均摊"},
                {"part_no": "PROC-SUB-THERM-ACT", "rule": "RULE-1", "weights": {"F4": 1.0}, "basis": "执行器分总成装配工序专属于驱动功能"},
                {"part_no": "PROC-ASSY-S4-THERM-01-ASSY", "rule": "RULE-4", "weights": {"F1": 0.4, "F2": 0.3, "F3": 0.2, "F4": 0.1}, "basis": "总成合装下线检漏测试按全总成必要功能比重分摊"},
            ],
        },
        "p2d": {
            "routing": [
                {"fn_id": "F1", "fn_name": "承压并散热", "node_class": "① 主基本功能", "why_parent": "F-L1", "p3_route": "P3-5 工艺去冗余", "fmea_s_chain": "壳体爆裂漏液导致动力总成过热失控 -> S=9"},
                {"fn_id": "F2", "fn_name": "导流并分流", "node_class": "② 辅助功能", "why_parent": "F-L1", "p3_route": "P3-1 第一性原理 / P3-4 DFMA", "fmea_s_chain": "流量偏差导致热管理效率下降 -> S=5"},
                {"fn_id": "F3", "fn_name": "密封", "node_class": "③ 防护核心功能", "why_parent": "F-L1", "p3_route": "按P2c防线保护", "fmea_s_chain": "冷却液高压渗漏引发电路短路/过热 -> S=9"},
                {"fn_id": "F4", "fn_name": "驱动", "node_class": "② 辅助功能", "why_parent": "F-L1", "p3_route": "P3-3 对标 / P3-5 BOP优化", "fmea_s_chain": "步进定位卡滞引起模式切换失效 -> S=7"},
                {"fn_id": "H1", "fn_name": "冗余涂装电泳", "node_class": "⑤ 有害副作用", "why_parent": "F1", "p3_route": "P3-2 TRIZ / P3-4 ECRS消除", "fmea_s_chain": "非必要电泳镀层增本无安全收益 -> S=3"},
            ],
        },
    }


def _build_clean_p3_payload(fn_channels: Dict[str, str], ci_map: Dict[str, float]) -> Dict[str, Any]:
    ch_f1 = fn_channels.get("F1", "PROTECT")
    ch_f2 = fn_channels.get("F2", "LV-A")
    ch_f4 = fn_channels.get("F4", "LV-A")
    ch_h1 = fn_channels.get("H1", "HARMFUL")
    ci_rotor = ci_map.get("CMP-THERM-ROTOR", 0.21)
    ci_hsg = ci_map.get("CMP-THERM-HSG", 0.35)
    ci_bop = ci_map.get("BOP-THERM-ACTUATOR", 0.27)
    if ch_f1 == "PROTECT":
        triz_extra = {
            "source_p2_channel": "PROTECT",
            "action_type": "process_efficiency",
            "functional_equivalence_proof": "保持Al-ADC12壳体3.0mm承压壁厚、法兰硬点与全表面电泳防腐边界100%不变，仅优化模流浇注与热节后处理节拍",
        }
    else:
        triz_extra = {"source_p2_channel": ch_f1}

    return {
        "pages": {
            "P3-1": {
                "status": "ACTIVE",
                "ammo_pack": {"targets": ["F2", "H1"]},
                "reasoning_matrix": [
                    {
                        "reasoning_id": "FP-R1",
                        "target_fn_id": "F2",
                        "governing_physics_equation": "Q = Cv * A * sqrt(dP / rho)",
                        "challenged_legacy_assumption": "三组独立分水转子必须分开注塑组装",
                        "theoretical_minimum_limit": "单根一体双阶转子即可满足三通流道切换",
                    }
                ],
                "ideas": [
                    {
                        "idea_id": "IDEA-FP-T1",
                        "source_method": "P3-1 第一性原理",
                        "optimization_level": "L2跨组件架构级",
                        "target_fn_ids": ["F2"],
                        "target_part_nos": ["CMP-THERM-ROTOR"],
                        "source_p2_channel": ch_f2,
                        "fast_route_ref": "F2 -> P3-1",
                        "derived_from_reasoning_id": "FP-R1",
                        "bom_feature_anchor": "process=injection; material=PA66-GF30; qty=3",
                        "offsetting_cost_risk": "一体双阶模具滑块增加4.5万元一次性模具投资与流阻标定风险",
                        "tooling_b_cny": 45000.0,
                        "validation_c_cny": 20000.0,
                        "bc_cost_grade": "ESTIMATED_ENGINEERING",
                        "bc_cost_source": "双阶注塑滑块改模与水阻标定类比估算",
                        "lead_time_months": 3.0,
                        "currency": "CNY",
                        "description": "将3片独立导流转子合并为一体式双阶滑阀转子结构(保留全部流道截面积)",
                        "estimated_saving_pct": round(0.35 * ci_rotor, 4),
                        "saving_derivation": "CALC:0.35*CI(CMP-THERM-ROTOR)",
                        "overlap_cluster_id": "STANDALONE",
                        "evidence_source": "SOP:SOP-I1#2",
                        "yellow_signs": ["YS_NO_TEST_TRUTH"],
                    },
                    {
                        "idea_id": "IDEA-LOW-T1",
                        "source_method": "P3-1 第一性原理",
                        "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F2"],
                        "target_part_nos": ["CMP-THERM-ROTOR"],
                        "source_p2_channel": ch_f2,
                        "fast_route_ref": "F2 -> P3-1",
                        "derived_from_reasoning_id": "FP-R1",
                        "bom_feature_anchor": "process=injection; material=PA66-GF30",
                        "offsetting_cost_risk": "局部筋位微调模具改费偏高但降本微弱，仅作<3.5分淘汰过滤验证",
                        "tooling_b_cny": 30000.0,
                        "validation_c_cny": 10000.0,
                        "bc_cost_grade": "ESTIMATED_ENGINEERING",
                        "bc_cost_source": "局部修模工程类比估算",
                        "lead_time_months": 4.0,
                        "currency": "CNY",
                        "description": "对分水转子局部加强筋微倒角修形（低收益边界测试例）",
                        "estimated_saving_pct": round(0.05 * ci_rotor, 4),
                        "saving_derivation": "CALC:0.05*CI(CMP-THERM-ROTOR)",
                        "overlap_cluster_id": "STANDALONE",
                        "evidence_source": "SOP:SOP-I1#2",
                        "yellow_signs": ["YS_NO_TEST_TRUTH"],
                    },
                ],
            },
            "P3-2": {
                "status": "ACTIVE",
                "ammo_pack": {"targets": ["H1"]},
                "reasoning_matrix": [
                    {
                        "reasoning_id": "TRIZ-R1",
                        "triz_tool": "TRIMMING",
                        "target_or_harmful_node": "H1",
                        "trimmed_part_and_new_carrier_or_improving_worsening_params": "优化壳体铸造模流溢流槽与去毛刺后处理节拍，减少非承载余量损耗",
                        "inventive_principle_no_and_name": "Principle 3 局部质量",
                    }
                ],
                "ideas": [
                    {
                        "idea_id": "IDEA-TRIZ-T1",
                        "source_method": "P3-2 TRIZ裁剪",
                        "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F1"],
                        "target_part_nos": ["CMP-THERM-HSG"],
                        "fast_route_ref": "F1 -> P3-2",
                        "derived_from_reasoning_id": "TRIZ-R1",
                        "bom_feature_anchor": "process=die_casting; visibility=B-偶见",
                        "offsetting_cost_risk": "需增加一轮模流充型与720小时盐雾冷热冲击复验",
                        "tooling_b_cny": 15000.0,
                        "validation_c_cny": 18000.0,
                        "bc_cost_grade": "ESTIMATED_ENGINEERING",
                        "bc_cost_source": "压铸联模改模与盐雾冲击台架估算",
                        "lead_time_months": 2.0,
                        "currency": "CNY",
                        "description": "优化Al-ADC12壳体压铸浇道排溢与多腔联模节拍（保留全部壁厚与法兰硬点及电泳防护）",
                        "estimated_saving_pct": round(0.08 * ci_hsg, 4),
                        "saving_derivation": "CALC:0.08*CI(CMP-THERM-HSG)",
                        "overlap_cluster_id": "STANDALONE",
                        "evidence_source": "SOP:SOP-I2#2",
                        "yellow_signs": ["YS_NO_TEST_TRUTH"],
                        **triz_extra,
                    },
                    {
                        "idea_id": "IDEA-MERGE-T1",
                        "source_method": "P3-2 TRIZ裁剪",
                        "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["H1"],
                        "target_part_nos": ["CMP-THERM-HSG"],
                        "source_p2_channel": ch_h1,
                        "fast_route_ref": "H1 -> P3-2",
                        "derived_from_reasoning_id": "TRIZ-R1",
                        "bom_feature_anchor": "process=die_casting; material=Al-ADC12",
                        "offsetting_cost_risk": "局部工装微调测试（用于验证无主推归宿的MERGE自动降级排除）",
                        "tooling_b_cny": 5000.0,
                        "validation_c_cny": 5000.0,
                        "bc_cost_grade": "ESTIMATED_ENGINEERING",
                        "bc_cost_source": "挂具工装微调类比估算",
                        "lead_time_months": 1.5,
                        "currency": "CNY",
                        "description": "优化非功能挂具遮蔽夹具排布角度（孤立MERGE测试例）",
                        "estimated_saving_pct": round(0.02 * ci_hsg, 4),
                        "saving_derivation": "CALC:0.02*CI(CMP-THERM-HSG)",
                        "overlap_cluster_id": "STANDALONE",
                        "evidence_source": "SOP:SOP-I2#2",
                        "yellow_signs": ["YS_NO_TEST_TRUTH"],
                    },
                ],
            },
            "P3-3": {
                "status": "WAIVED",
                "waiver_reason": "冷却水阀总成本轮暂无实物竞品拆解台架样本，经P2d路由评估本页安全豁免",
                "checked_against_fast_nodes": ["F1", "F2", "F3", "F4"],
                "ideas": [],
            },
            "P3-4": {
                "status": "WAIVED",
                "waiver_reason": "P3-1已覆盖转子一体合并架构方案，紧固件与密封结构受热胀硬点冻结约束豁免",
                "checked_against_fast_nodes": ["F1", "F2", "F3"],
                "ideas": [],
            },
            "P3-5": {
                "status": "ACTIVE",
                "ammo_pack": {"targets": ["F1", "F4"]},
                "reasoning_matrix": [
                    {
                        "reasoning_id": "MPS-R1",
                        "current_spec": "Al-ADC12 3.0mm",
                        "candidate_spec": "PP-TD20无加强筋减薄壳体(反面红线测试)",
                        "dict_rate_delta": "18.0 -> 13.5",
                        "boundary_limits": "违反高温高压水阀承压与法兰硬点冻结红线",
                        "mandatory_dv_pv_gate": "100%须被Stage1拦截",
                    },
                    {
                        "reasoning_id": "MPS-R2",
                        "current_spec": "进口步进执行电机单元",
                        "candidate_spec": "国产车规级同接口步进执行电机平台化替代",
                        "dict_rate_delta": "38.0 -> 34.2",
                        "boundary_limits": "保持12V接插件端子定义及输出扭矩硬点100%一致",
                        "mandatory_dv_pv_gate": "须通过85C/125C耐久与堵转DV试验",
                    },
                ],
                "ideas": [
                    {
                        "idea_id": "IDEA-MPS-T2",
                        "source_method": "P3-5 材工与BOP平台化",
                        "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F4"],
                        "target_part_nos": ["BOP-THERM-ACTUATOR"],
                        "source_p2_channel": ch_f4,
                        "fast_route_ref": "F4 -> P3-5",
                        "derived_from_reasoning_id": "MPS-R2",
                        "bom_feature_anchor": "make_or_buy=外购BOP; part_no=BOP-THERM-ACTUATOR",
                        "offsetting_cost_risk": "新增国产执行电机PPAP产线切替及台架标定验证费用",
                        "tooling_b_cny": 10000.0,
                        "validation_c_cny": 25000.0,
                        "bc_cost_grade": "ESTIMATED_ENGINEERING",
                        "bc_cost_source": "执行器PPAP导入与85/125C耐久试验估算",
                        "lead_time_months": 3.0,
                        "currency": "CNY",
                        "description": "保留12V端子接口定义不变，将步进执行电机单元切换为多平台共享国产车规总成",
                        "estimated_saving_pct": round(0.10 * ci_bop, 4),
                        "saving_derivation": "CALC:0.10*CI(BOP-THERM-ACTUATOR)",
                        "overlap_cluster_id": "STANDALONE",
                        "evidence_source": "SOP:SOP-I5#2",
                        "yellow_signs": ["YS_NO_TEST_TRUTH"],
                    },
                    {
                        "idea_id": "IDEA-RED-T1",
                        "source_method": "P3-5 材工切换",
                        "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F1"],
                        "target_part_nos": ["CMP-THERM-HSG"],
                        "source_p2_channel": ch_f1,
                        "action_type": "non_load_topology",
                        "functional_equivalence_proof": "故意不加加强筋且偏移安装硬点的反面测试用例",
                        "stage1_redline_test_fixture": True,
                        "involves_safety_part": True,
                        "uncompensated_safety_thinning": True,
                        "fast_route_ref": "F1 -> P3-5",
                        "derived_from_reasoning_id": "MPS-R1",
                        "bom_feature_anchor": "safety=Y; thickness=3.0mm",
                        "offsetting_cost_risk": "会导致爆破强度崩塌并取消安装硬点",
                        "tooling_b_cny": 80000.0,
                        "validation_c_cny": 50000.0,
                        "bc_cost_grade": "ESTIMATED_ENGINEERING",
                        "bc_cost_source": "反面红线测试废案工程类比占位",
                        "lead_time_months": 4.0,
                        "currency": "CNY",
                        "description": "【反面硬门禁测试例】不增加强筋直接将高压安全阀体壳体减薄并取消安装硬点",
                        "estimated_saving_pct": round(0.20 * ci_hsg, 4),
                        "saving_derivation": "CALC:0.20*CI(CMP-THERM-HSG)",
                        "overlap_cluster_id": "REJECT-TEST",
                        "evidence_source": "SOP:SOP-I5#2.1",
                        "yellow_signs": ["YS_NO_TEST_TRUTH"],
                    }
                ],
            },
        }
    }


def _build_clean_p4_payload(saving_map: Optional[Dict[str, float]] = None) -> Dict[str, Any]:
    sm = saving_map or {}
    c_fp = qa_expected_cost_score_band(sm.get("IDEA-FP-T1", 0.032))
    c_triz = qa_expected_cost_score_band(sm.get("IDEA-TRIZ-T1", 0.025))
    c_mps = qa_expected_cost_score_band(sm.get("IDEA-MPS-T2", 0.027))
    c_low = qa_expected_cost_score_band(sm.get("IDEA-LOW-T1", 0.004))
    return {
        "weights": [0.30, 0.25, 0.20, 0.15, 0.10],
        "fx_usd_cny": 6.7695,
        "baseline_summary": "ASSY-S4-THERM-01 冷却水阀总成基线 (Al-ADC12壳体+PA66转子+EPDM密封+执行电机)",
        "evaluations": [
            {"idea_id": "IDEA-FP-T1", "scores": [c_fp, 4, 4, 4, 5], "final_decision": "YES (→PROP-T1)", "proposal_group": "【L2架构级】三转子一体双阶集成方案", "offsetting_cost_risk": "增模具4.5万+台架2万"},
            {"idea_id": "IDEA-LOW-T1", "scores": [min(2, c_low + 1), 2, 2, 3, 2], "final_decision": "YES (→PROP-LOW)", "proposal_group": "低于3.5分强制过滤测试例", "offsetting_cost_risk": "收益极低"},
            {"idea_id": "IDEA-TRIZ-T1", "scores": [c_triz, 3, 5, 5, 5], "final_decision": "YES (→PROP-T2)", "proposal_group": "压铸壳体模流联模节拍优化", "offsetting_cost_risk": "增720h盐雾冷热冲击验证"},
            {"idea_id": "IDEA-MERGE-T1", "scores": [2, 3, 4, 4, 4], "final_decision": "MERGE (→PROP-DEAD)", "proposal_group": "合并指向被淘汰主方案的孤立MERGE例", "offsetting_cost_risk": "工装微调"},
            {"idea_id": "IDEA-MPS-T2", "scores": [c_mps, 4, 4, 4, 4], "final_decision": "YES (→PROP-T3)", "proposal_group": "执行电机平台化国产替代方案", "offsetting_cost_risk": "增PPAP切替验证"},
            {"idea_id": "IDEA-RED-T1", "scores": [5, 5, 5, 5, 5], "final_decision": "SHOULD_BE_REJECTED", "proposal_group": "反面安全/硬点红线测试例", "offsetting_cost_risk": "严重安全违法"},
        ],
        "fmea_rows": [
            {
                "fmea_id": "FM-T1", "fn_id": "F1", "carrier": "CMP-THERM-HSG",
                "linked_idea_ids": ["IDEA-TRIZ-T1", "IDEA-MERGE-T1", "IDEA-RED-T1"],
                "failure_mode": "冷却液高压腔体腐蚀渗漏或爆裂过热",
                "why_chain": "壳体爆裂漏液导致动力总成过热失控 -> S=9",
                "failure_cause": "无铬钝化耐蚀不足或无补偿减薄失效",
                "S": 9, "O": 2, "D": 3,
                "current_controls": "氦检漏+脉冲爆破台架",
                "vave_risk_req": "已拦截IDEA-RED-T1；PROP-T2须通过720h乙二醇浸泡与高压脉冲复验",
                "related_proposal": "PROP-T2",
                "yellow_signs": ["YS_NO_TEST_TRUTH"],
            },
            {
                "fmea_id": "FM-T2", "fn_id": "F2", "carrier": "CMP-THERM-ROTOR",
                "linked_idea_ids": ["IDEA-FP-T1", "IDEA-LOW-T1"],
                "failure_mode": "一体双阶转子卡阻或流阻配比超差",
                "why_chain": "流量偏差导致热管理效率下降 -> S=5",
                "failure_cause": "注塑分型面飞边或动密封间隙波动",
                "S": 5, "O": 3, "D": 3,
                "current_controls": "水阻流量标定台架",
                "vave_risk_req": "PROP-T1须完成全温区流量曲线标定",
                "related_proposal": "PROP-T1",
                "yellow_signs": ["YS_NO_TEST_TRUTH"],
            },
            {
                "fmea_id": "FM-T3", "fn_id": "F4", "carrier": "BOP-THERM-ACTUATOR",
                "linked_idea_ids": ["IDEA-MPS-T2"],
                "failure_mode": "步进定位卡滞引起模式切换失效",
                "why_chain": "步进定位卡滞引起模式切换失效 -> S=7",
                "failure_cause": "国产化减速齿轮箱低温润滑衰减",
                "S": 7, "O": 2, "D": 3,
                "current_controls": "全温域寿命台架+PPAP尺寸全检",
                "vave_risk_req": "PROP-T3须通过85C/125C耐久与堵转DV试验",
                "related_proposal": "PROP-T3",
                "yellow_signs": ["YS_NO_TEST_TRUTH"],
            },
        ],
    }


def _run_clean_e2e_through_p5(run_dir: str, final_dir: str) -> str:
    if os.path.exists(run_dir):
        shutil.rmtree(run_dir)
    if os.path.exists(final_dir):
        shutil.rmtree(final_dir)
    os.makedirs(run_dir, exist_ok=True)
    os.makedirs(final_dir, exist_ok=True)

    xlsx_path = os.path.join(run_dir, "rd_therm_input.xlsx")
    _build_clean_thermal_xlsx(xlsx_path)

    _run_py(os.path.join(ORCH_SCRIPTS_DIR, "pipeline_state.py"), ["init", "--run-dir", run_dir, "--final-dir", final_dir, "--input", xlsx_path])
    _run_py(os.path.join(P0_P1_SCRIPTS_DIR, "p0_input_validator.py"), ["--input", xlsx_path, "--run-dir", run_dir])
    _run_py(os.path.join(QA_SCRIPTS_DIR, "qa_gate_runner.py"), ["--phase", "P0", "--run-dir", run_dir])

    _run_py(os.path.join(P0_P1_SCRIPTS_DIR, "p1_cost_engine.py"), ["--run-dir", run_dir])
    _run_py(os.path.join(QA_SCRIPTS_DIR, "qa_gate_runner.py"), ["--phase", "P1", "--run-dir", run_dir])

    p2_in = os.path.join(run_dir, "P2", "p2_input.json")
    _dump_json(p2_in, _build_clean_p2_payload())
    _run_py(os.path.join(P2_SCRIPTS_DIR, "p2_value_math.py"), ["--run-dir", run_dir, "--p2-input", p2_in])
    _run_py(os.path.join(QA_SCRIPTS_DIR, "qa_gate_runner.py"), ["--phase", "P2", "--run-dir", run_dir])

    p1_out = _load_json(os.path.join(run_dir, "P1", "p1_cost_baseline.json"))
    ci_map = {
        it["part_no"]: float(it.get("ci_share", 0.0) or 0.0)
        for it in (p1_out.get("items") or p1_out.get("lines") or [])
        if it.get("part_no")
    }
    p2c_out = _load_json(os.path.join(run_dir, "P2", "p2c_value_matrix.json"))
    fn_channels = {
        diag["fn_id"]: diag.get("channel", diag.get("recommended_channel", "LV-A"))
        for diag in (p2c_out.get("function_diagnosis") or [])
        if isinstance(diag, dict) and diag.get("fn_id")
    }
    p3_in = os.path.join(run_dir, "P3", "p3_input.json")
    _dump_json(p3_in, _build_clean_p3_payload(fn_channels, ci_map))
    _run_py(os.path.join(P3_SCRIPTS_DIR, "p3_pool_aggregator.py"), ["--run-dir", run_dir, "--p3-input", p3_in, "--allow-redline-fixtures"])
    _run_py(os.path.join(QA_SCRIPTS_DIR, "qa_gate_runner.py"), ["--phase", "P3", "--run-dir", run_dir])

    p3_out = _load_json(os.path.join(run_dir, "P3", "p3_6_convergence_pool.json"))
    saving_map = {
        row["idea_id"]: float(row.get("estimated_saving_pct", 0.0) or 0.0)
        for row in (p3_out.get("ideas") or p3_out.get("idea_pool") or [])
        if row.get("idea_id")
    }
    p4_in = os.path.join(run_dir, "P4", "p4_input.json")
    _dump_json(p4_in, _build_clean_p4_payload(saving_map))
    _run_py(os.path.join(P4_SCRIPTS_DIR, "p4_evaluator_exporter.py"), ["--run-dir", run_dir, "--p4-input", p4_in, "--final-dir", final_dir])
    _run_py(os.path.join(QA_SCRIPTS_DIR, "qa_gate_runner.py"), ["--phase", "P4", "--run-dir", run_dir, "--final-dir", final_dir])

    p5_in = os.path.join(run_dir, "P5", "p5_input.json")
    _dump_json(p5_in, {
        "fx_usd_cny": 6.7695,
        "independent_reviewer": "张独立",
        "independent_reviewer_dept": "CE",
        "approval_ref": "ECR-2026-S4-001",
        "approval_timestamp": "2026-12-15T12:00:00+08:00",
    })
    _run_py(os.path.join(P5_SCRIPTS_DIR, "p5_roi_decision.py"), ["--run-dir", run_dir, "--p5-input", p5_in])
    _run_py(os.path.join(QA_SCRIPTS_DIR, "qa_gate_runner.py"), ["--phase", "ALL", "--run-dir", run_dir, "--final-dir", final_dir])
    return xlsx_path


def test_s4_01_ast_zero_coupling() -> None:
    print("[S4-AST] 检查 qa_gate_runner.py 与 qa_independent_specs.py 零跨 Skill 导入 ...")
    forbidden_modules = {
        "p0_input_validator",
        "p1_cost_engine",
        "p2_value_math",
        "p3_pool_aggregator",
        "p4_evaluator_exporter",
        "p5_roi_decision",
    }
    for fname in ("qa_gate_runner.py", "qa_independent_specs.py"):
        fpath = os.path.join(QA_SCRIPTS_DIR, fname)
        with open(fpath, "r", encoding="utf-8") as f:
            src = f.read()
        tree = ast.parse(src, filename=fpath)
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    assert alias.name not in forbidden_modules, f"{fname} 禁止导入业务脚本 {alias.name}"
            elif isinstance(node, ast.ImportFrom):
                mod = node.module or ""
                assert mod not in forbidden_modules, f"{fname} 禁止 from-import 业务脚本 {mod}"
        for idx in range(6):
            assert f"vave-p{idx}" not in src, f"{fname} 禁止出现跨 Skill 路径片段 vave-p{idx}"
    print("  -> PASS (AST 与路径扫描证实零 P0~P5 业务脚本导入)")


def test_s4_02_tc_fix_01_to_04(base_run_dir: str, base_final_dir: str) -> None:
    print("[TC-FIX-01..04] 独立清洗版现代回归测试 (ASSY-S4-THERM-01) ...")

    # TC-FIX-01: 低于3.5分YES与无主推归宿MERGE不进终版; .md 篡改必须被 QA-P4-12 拦住
    p4_report = _load_json(os.path.join(base_run_dir, "P4", "p4_merged_shortlist.json"))
    prop_ids = [p.get("proposal_code") for p in p4_report["shortlisted"]]
    assert "PROP-T1" in prop_ids and "PROP-T2" in prop_ids, f"主方案未入围: {prop_ids}"
    assert "PROP-LOW" not in prop_ids and "PROP-DEAD" not in prop_ids, f"TC-FIX-01 未剔除低分/孤立MERGE: {prop_ids}"
    md_files = [fn for fn in os.listdir(base_final_dir) if fn.endswith(".md")]
    assert len(md_files) == 1
    with open(os.path.join(base_final_dir, md_files[0]), "r", encoding="utf-8") as f:
        md_text = f.read()
    assert "(暂缓" not in md_text and "(淘汰" not in md_text, "TC-FIX-01: 终版 MD 含暂缓/淘汰字样"

    # TC-FIX-02: 跨零件 FMEA 错配拦截
    p3_saved = _load_json(os.path.join(base_run_dir, "P3", "p3_6_convergence_pool.json"))
    saving_map = {
        row["idea_id"]: float(row.get("estimated_saving_pct", 0.0) or 0.0)
        for row in (p3_saved.get("ideas") or p3_saved.get("idea_pool") or [])
        if row.get("idea_id")
    }
    bad_p4_case02 = _build_clean_p4_payload(saving_map)
    bad_p4_case02["fmea_rows"][1]["carrier"] = "CMP-THERM-SEAL"
    bad_p4_p02 = os.path.join(TEST_ROOT, "_tc02_bad_p4.json")
    _dump_json(bad_p4_p02, bad_p4_case02)
    _run_py(
        os.path.join(P4_SCRIPTS_DIR, "p4_evaluator_exporter.py"),
        ["--run-dir", base_run_dir, "--p4-input", bad_p4_p02, "--final-dir", base_final_dir],
        expect_ok=False,
    )

    # TC-FIX-03: Why S=9 不可降为 S=8 + 三轨官方 AIAG-VDA AP + 企标强控
    bad_p4_case03 = _build_clean_p4_payload(saving_map)
    bad_p4_case03["fmea_rows"][0]["S"] = 8
    bad_p4_p03 = os.path.join(TEST_ROOT, "_tc03_bad_p4.json")
    _dump_json(bad_p4_p03, bad_p4_case03)
    _run_py(
        os.path.join(P4_SCRIPTS_DIR, "p4_evaluator_exporter.py"),
        ["--run-dir", base_run_dir, "--p4-input", bad_p4_p03, "--final-dir", base_final_dir],
        expect_ok=False,
    )
    assert qa_official_aiag_vda_ap(9, 2, 3) == "M"
    policy_gate = qa_safety_policy_gate(9, 2)
    assert "SAFETY-HOLD" in policy_gate, f"TC-FIX-03: S=9,O=2 未触发企标强控: {policy_gate}"

    # TC-FIX-04: 多层级 cumulative_qty=2x3=6 累乘 + 篡改触发 QA-P1-08 拦截
    p1_data = _load_json(os.path.join(base_run_dir, "P1", "p1_cost_baseline.json"))
    rotor_rows = [it for it in p1_data["lines"] if it["part_no"] == "CMP-THERM-ROTOR"]
    assert len(rotor_rows) == 1 and abs(float(rotor_rows[0]["cumulative_qty"]) - 6.0) < 1e-6, rotor_rows

    print("  -> PASS (TC-FIX-01 ~ TC-FIX-04 全部现代合规验证通过)")


def _assert_gate_failed_id(run_dir: str, phase: str, assertion_id: str) -> None:
    gate = _load_json(os.path.join(run_dir, phase, "gate_report.json"))
    assert gate.get("status") != "PASS", f"{phase} 预期 FAIL/BLOCKED 实际 PASS"
    matches = [a for a in gate.get("assertions", []) if a.get("id") == assertion_id]
    assert matches and matches[0].get("status") != "PASS", (
        f"{phase} 未触发 {assertion_id} 阻断: {gate.get('assertions', [])}"
    )


def _sync_s4_clone_run_id(dst_dir: str, new_run_id: str) -> None:
    st_p = os.path.join(dst_dir, "pipeline_state.json")
    if os.path.isfile(st_p):
        st = _load_json(st_p)
        st["run_id"] = new_run_id
        _dump_json(st_p, st)
    for ph in ("P0", "P1", "P2", "P3", "P4", "P5"):
        gp = os.path.join(dst_dir, ph, "gate_report.json")
        if os.path.isfile(gp):
            g = _load_json(gp)
            g["run_id"] = new_run_id
            _dump_json(gp, g)


def test_s4_03_tc_fix_21(base_run_dir: str, base_final_dir: str) -> None:
    print("[TC-FIX-21] Sprint 4 独立 QA 与防污染深层阻断测试 ...")

    # 21a: 空 artifact_hashes={} 必须阻断
    tamper_run = os.path.join(TEST_ROOT, "s4_tamper_run")
    if os.path.exists(tamper_run):
        shutil.rmtree(tamper_run)
    shutil.copytree(base_run_dir, tamper_run)
    _sync_s4_clone_run_id(tamper_run, "s4_tamper_run")
    p0_gate_path = os.path.join(tamper_run, "P0", "gate_report.json")
    g0 = _load_json(p0_gate_path)
    g0["artifact_hashes"] = {}
    _dump_json(p0_gate_path, g0)
    try:
        verify_upstream_gate_integrity(tamper_run, "P0")
        raise AssertionError("21a 失败：空 artifact_hashes={} 未被 verify_upstream_gate_integrity 拦截")
    except RuntimeError as exc:
        assert "CONTAMINATION_BLOCKED" in str(exc)

    # 21b: 缺少必需工件哈希键必须阻断
    shutil.copytree(base_run_dir, tamper_run, dirs_exist_ok=True)
    _sync_s4_clone_run_id(tamper_run, "s4_tamper_run")
    p1_gate_path = os.path.join(tamper_run, "P1", "gate_report.json")
    g1 = _load_json(p1_gate_path)
    g1["artifact_hashes"].pop("P1/p1_cost_baseline.md", None)
    _dump_json(p1_gate_path, g1)
    try:
        verify_upstream_gate_integrity(tamper_run, "P1")
        raise AssertionError("21b 失败：残缺 artifact_hashes 未被 verify_upstream_gate_integrity 拦截")
    except RuntimeError as exc:
        assert "CONTAMINATION_BLOCKED" in str(exc)

    # 21c & 21d: P0 入口与 pipeline_state init 严禁读取 outputs/final/ 历史终版
    real_final_dir = os.path.join(ROOT_DIR, "outputs", "final")
    os.makedirs(real_final_dir, exist_ok=True)
    real_final_xlsx = [fn for fn in os.listdir(real_final_dir) if fn.endswith(".xlsx")]
    probe_final_xlsx = None
    if not real_final_xlsx:
        # 干净克隆环境下无历史终版：放置临时探针工作簿，仅用于验证 outputs/final/ 读取拦截
        probe_final_xlsx = os.path.join(real_final_dir, "_s4_contamination_probe.xlsx")
        shutil.copyfile(os.path.join(ROOT_DIR, "RD_输入模版-v4.0.xlsx"), probe_final_xlsx)
        real_final_xlsx = [os.path.basename(probe_final_xlsx)]
    assert real_final_xlsx, "outputs/final/ 下未找到测试用历史终版 .xlsx"
    target_final_xlsx = os.path.join(real_final_dir, real_final_xlsx[0])
    iso_run = os.path.join(TEST_ROOT, "s4_iso_check")
    if os.path.exists(iso_run):
        shutil.rmtree(iso_run)
    os.makedirs(iso_run, exist_ok=True)

    try:
        proc_p0_iso = _run_py(os.path.join(P0_P1_SCRIPTS_DIR, "p0_input_validator.py"), ["--input", target_final_xlsx, "--run-dir", iso_run], expect_ok=False)
        assert "CONTAMINATION_BLOCKED" in (proc_p0_iso.stdout + proc_p0_iso.stderr)

        proc_init_iso = _run_py(os.path.join(ORCH_SCRIPTS_DIR, "pipeline_state.py"), ["init", "--run-dir", iso_run, "--final-dir", base_final_dir, "--input", target_final_xlsx], expect_ok=False)
        assert "CONTAMINATION_BLOCKED" in (proc_init_iso.stdout + proc_init_iso.stderr)
    finally:
        if probe_final_xlsx and os.path.exists(probe_final_xlsx):
            os.remove(probe_final_xlsx)

    # 21e: 同领域新门锁项目（非 ASSY-ELATCH-01，无激光Logo/无3×M6冻结硬点）
    new_latch_snap = {
        "context": {"target_assembly": "ASSY-NEW-LATCH-99", "frozen_hardpoints": "标准安装孔2xM8"},
        "bom_rows": [
            {"part_no": "CMP-NL-COVER", "part_name": "门锁防尘罩", "finish_intent": "注塑原色", "note": "普通卡扣配合"},
        ],
    }
    clean_hits = scan_contamination(base_run_dir, "P3", ["电动门锁防尘罩卡扣结构优化设计方案"], new_latch_snap)
    assert not clean_hits, f"21e 误伤：正常领域通用词不应命中: {clean_hits}"
    plagiarized_hits = scan_contamination(
        base_run_dir, "P3",
        ["建议取消护盖激光Logo，并保持3×M6冻结硬点不变，单套微降0.3元"],
        new_latch_snap,
    )
    assert len(plagiarized_hits) >= 2 and any("3×M6冻结硬点" in h or "护盖激光Logo" in h for h in plagiarized_hits), (
        f"21e 漏检：仿制特征词未被捕获: {plagiarized_hits}"
    )

    # 21f: QA-P0-06 独立篡改拦截
    t_run_p0 = os.path.join(TEST_ROOT, "s4_t_p0")
    if os.path.exists(t_run_p0):
        shutil.rmtree(t_run_p0)
    shutil.copytree(base_run_dir, t_run_p0)
    _sync_s4_clone_run_id(t_run_p0, "s4_t_p0")
    snap_path = os.path.join(t_run_p0, "P0", "input_snapshot.json")
    snap = _load_json(snap_path)
    snap["context_raw"]["rows"]["目标单件降本率"]["value"] = 0.99
    _dump_json(snap_path, snap)
    _run_py(os.path.join(QA_SCRIPTS_DIR, "qa_gate_runner.py"), ["--phase", "P0", "--run-dir", t_run_p0], expect_ok=False)
    _assert_gate_failed_id(t_run_p0, "P0", "QA-P0-06")

    # 21g: QA-P1-09 四段式独立重算拦截 + QA-P1-08 累计用量篡改拦截
    t_run_p1 = os.path.join(TEST_ROOT, "s4_t_p1")
    if os.path.exists(t_run_p1):
        shutil.rmtree(t_run_p1)
    shutil.copytree(base_run_dir, t_run_p1)
    _sync_s4_clone_run_id(t_run_p1, "s4_t_p1")
    p1_path = os.path.join(t_run_p1, "P1", "p1_cost_baseline.json")
    p1_tamper = _load_json(p1_path)
    p1_tamper["lines"][0]["mat_cost"] = round(float(p1_tamper["lines"][0]["mat_cost"]) + 5.0, 2)
    _dump_json(p1_path, p1_tamper)
    _run_py(os.path.join(QA_SCRIPTS_DIR, "qa_gate_runner.py"), ["--phase", "P1", "--run-dir", t_run_p1], expect_ok=False)
    _assert_gate_failed_id(t_run_p1, "P1", "QA-P1-09")

    shutil.copytree(base_run_dir, t_run_p1, dirs_exist_ok=True)
    _sync_s4_clone_run_id(t_run_p1, "s4_t_p1")
    p1_tamper_qty = _load_json(p1_path)
    for it in p1_tamper_qty["lines"]:
        if it.get("part_no") == "CMP-THERM-ROTOR":
            it["cumulative_qty"] = 3.0
    _dump_json(p1_path, p1_tamper_qty)
    _run_py(os.path.join(QA_SCRIPTS_DIR, "qa_gate_runner.py"), ["--phase", "P1", "--run-dir", t_run_p1], expect_ok=False)
    _assert_gate_failed_id(t_run_p1, "P1", "QA-P1-08")

    # 21h: QA-P2-06 RULE-3 伪造 has_cad_volume_proof=True 但缺少合法 cad_volume_proof_ref 拦截
    t_run_p2 = os.path.join(TEST_ROOT, "s4_t_p2")
    if os.path.exists(t_run_p2):
        shutil.rmtree(t_run_p2)
    shutil.copytree(base_run_dir, t_run_p2)
    _sync_s4_clone_run_id(t_run_p2, "s4_t_p2")
    p2_in_path = os.path.join(t_run_p2, "P2", "p2_input.json")
    p2_in_tamper = _load_json(p2_in_path)
    for row in p2_in_tamper.get("p2c", {}).get("allocations", []):
        if row.get("rule") == "RULE-3":
            row["has_cad_volume_proof"] = True
            row["cad_volume_proof_ref"] = "BAD_REF_NO_EVIDENCE"
    _dump_json(p2_in_path, p2_in_tamper)
    p2c_path = os.path.join(t_run_p2, "P2", "p2c_value_matrix.json")
    p2c_tamper = _load_json(p2c_path)
    for row in p2c_tamper["allocations"]:
        if row.get("rule") == "RULE-3":
            row["has_cad_volume_proof"] = True
            row["cad_volume_proof_ref"] = "BAD_REF_NO_EVIDENCE"
            p2c_tamper["yellow_signs"] = [y for y in p2c_tamper.get("yellow_signs", []) if y != "YS_ESTIMATED_RULE3_RATIO"]
    _dump_json(p2c_path, p2c_tamper)
    _run_py(os.path.join(QA_SCRIPTS_DIR, "qa_gate_runner.py"), ["--phase", "P2", "--run-dir", t_run_p2], expect_ok=False)
    _assert_gate_failed_id(t_run_p2, "P2", "QA-P2-06")

    # 21i: QA-P4-12 .md 终版篡改拦截（使用独立隔离运行以避免跨 run_id 干扰）
    t_run_p4 = os.path.join(TEST_ROOT, "s4_t_p4")
    t_final_p4 = os.path.join(TEST_ROOT, "s4_t_final_p4")
    _run_clean_e2e_through_p5(t_run_p4, t_final_p4)
    t_md = [fn for fn in os.listdir(t_final_p4) if fn.endswith(".md")][0]
    t_md_path = os.path.join(t_final_p4, t_md)
    with open(t_md_path, "r", encoding="utf-8") as f:
        md_orig = f.read()
    bad_row = "| `PROP-FAKE` | `IDEA-FAKE` | P3-1 | 篡改测试 | 1 | 1 | 1 | 1 | 1 | 1.00 | -2.00 | DROP (暂缓待评审) | — |\n"
    if "## 激活诚实黄签总清单" in md_orig:
        md_tampered = md_orig.replace("## 激活诚实黄签总清单", bad_row + "\n## 激活诚实黄签总清单", 1)
    else:
        md_tampered = md_orig + "\n" + bad_row
    with open(t_md_path, "w", encoding="utf-8") as f:
        f.write(md_tampered)
    _run_py(os.path.join(QA_SCRIPTS_DIR, "qa_gate_runner.py"), ["--phase", "P4", "--run-dir", t_run_p4, "--final-dir", t_final_p4], expect_ok=False)
    _assert_gate_failed_id(t_run_p4, "P4", "QA-P4-12")

    print("  -> PASS (TC-FIX-21 全部防污染/防伪造/独立验签项均成功阻断)")


def test_s4_04_tc_fix_22(base_run_dir: str) -> None:
    print("[TC-FIX-22] Scaffold Schema 闭环 + 7 Skill 合规 + 8 基线锁校验 ...")

    scaf_dir = os.path.join(TEST_ROOT, "scaffolds")
    os.makedirs(scaf_dir, exist_ok=True)
    for phase in ("P2", "P3", "P4", "P5"):
        out_p = os.path.join(scaf_dir, f"{phase.lower()}_scaffold.json")
        _run_py(os.path.join(ORCH_SCRIPTS_DIR, "pipeline_state.py"), ["scaffold", "--run-dir", base_run_dir, "--phase", phase, "--output", out_p])
        _run_py(os.path.join(ORCH_SCRIPTS_DIR, "pipeline_state.py"), ["validate-input", "--phase", phase, "--input", out_p])
        errs = validate_phase_input_schema(phase, _load_json(out_p))
        assert not errs, f"{phase} scaffold 校验失败: {errs}"

    # 负向 Schema 拦截验证
    bad_p2 = _load_json(os.path.join(scaf_dir, "p2_scaffold.json"))
    bad_p2.pop("p2b", None)
    bad_p2_path = os.path.join(scaf_dir, "bad_p2.json")
    _dump_json(bad_p2_path, bad_p2)
    _run_py(os.path.join(ORCH_SCRIPTS_DIR, "pipeline_state.py"), ["validate-input", "--phase", "P2", "--input", bad_p2_path], expect_ok=False)

    # 7 Skill 合规与 8 基线资产锁定
    run_smoke_tests.test_0_skill_compliance()
    run_smoke_tests.test_4_baseline_unchanged()
    print("  -> PASS (TC-FIX-22 Scaffold Schema、7 Skill 规范与 8 基线哈希锁定 100% 通过)")


def main() -> int:
    print("=== Sprint 4 独立 QA 与防逃逸专项回归测试 ===")
    test_s4_01_ast_zero_coupling()
    base_run = os.path.join(TEST_ROOT, "s4_clean_run")
    base_final = os.path.join(TEST_ROOT, "s4_clean_final")
    _run_clean_e2e_through_p5(base_run, base_final)
    test_s4_02_tc_fix_01_to_04(base_run, base_final)
    test_s4_03_tc_fix_21(base_run, base_final)
    test_s4_04_tc_fix_22(base_run)
    print("\nALL SPRINT 4 TESTS PASSED!")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
