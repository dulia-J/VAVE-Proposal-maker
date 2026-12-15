# -*- coding: utf-8 -*-
"""
Round 2 真实数据全链路回归实跑脚本：
- r2_case_a: 2011 Honda Accord 前悬架核心结构总成 (COST_L1 实价模式, P0->P4 全链路 + Stage1 红线拦截)
- r2_case_b: 2011 Honda Accord LWV 后衣帽架总成 (COST_L3 无报价估算模式 + 黄签机制, P0->P4 全链路 + Stage1 红线拦截)
- r2_case_c: 2011 Honda Accord 后桥总成 (天然缺项 -> P0 BLOCKED 阻断 + P1 拒跑)
所有运行严格调用 .agents/skills/ 脚本，完整记录 run.log 至 outputs/audit_trail/<run_id>/run.log。
"""

from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
from datetime import datetime

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
PY = sys.executable

ORCH = ".agents/skills/vave-proposal-maker/scripts/pipeline_state.py"
P0_SC = ".agents/skills/vave-p0-p1-intake-cost/scripts/p0_input_validator.py"
P1_SC = ".agents/skills/vave-p0-p1-intake-cost/scripts/p1_cost_engine.py"
P2_SC = ".agents/skills/vave-p2-function-fast/scripts/p2_value_math.py"
P3_SC = ".agents/skills/vave-p3-innovation/scripts/p3_pool_aggregator.py"
P4_SC = ".agents/skills/vave-p4-eval-fmea/scripts/p4_evaluator_exporter.py"
QA_SC = ".agents/skills/vave-qa-gatekeeper/scripts/qa_gate_runner.py"


def exec_logged(cmd: list[str], log_lines: list[str], expect_rc: int = 0) -> int:
    proc = subprocess.run(cmd, cwd=ROOT, capture_output=True, text=True, encoding="utf-8")
    log_lines.append("\n$ " + " ".join(cmd))
    log_lines.append(f"RC={proc.returncode}")
    if proc.stdout.strip():
        log_lines.append("STDOUT:\n" + proc.stdout.strip())
    if proc.stderr.strip():
        log_lines.append("STDERR:\n" + proc.stderr.strip())
    if proc.returncode != expect_rc:
        raise RuntimeError(f"Unexpected RC={proc.returncode} (expected {expect_rc}) for: {' '.join(cmd)}")
    return proc.returncode


def build_case_a_payloads(p1: dict) -> tuple[dict, dict, dict]:
    ci_by = {x["part_no"]: x["ci_share"] for x in p1["lines"]}
    p2_payload = {
        "p2a": {
            "functions": [
                {
                    "fn_id": "F-L1",
                    "fn_name": "保障 + 前悬架结构承载与操纵安全",
                    "l2_sub": "L1总成",
                    "why_parent": "整车FMVSS/IIHS法规与操控安全",
                    "interface_flow": "连接车身前纵梁与车轮轮毂",
                    "carrier_part_nos": ["ASSY-ACCORD-FSUSP-01"],
                    "safety_reg_flag": "Y",
                    "test1": "Y", "test2": "Y", "test3": "N",
                    "is_high_level": True, "is_harmful": False,
                    "evidence_source": "INPUT:RD-BOM输入表!R7; RESEARCH:DOT_HS_811_666_Sec5.11.1",
                },
                {
                    "fn_id": "F1",
                    "fn_name": "支撑并传递 + 动力总成与前轴碰撞载荷",
                    "l2_sub": "ASSY-ACCORD-FSUSP-01",
                    "why_parent": "F-L1",
                    "interface_flow": "连接车身纵梁安装硬点",
                    "carrier_part_nos": ["CMP-FSUSP-KFRAME-01"],
                    "safety_reg_flag": "Y",
                    "test1": "Y", "test2": "Y", "test3": "N",
                    "evidence_source": "INPUT:RD-BOM输入表!R8; RESEARCH:DOT_HS_811_666_p199",
                },
                {
                    "fn_id": "F2",
                    "fn_name": "引导并约束 + 前轮双叉臂运动与路面冲击",
                    "l2_sub": "ASSY-ACCORD-FSUSP-01",
                    "why_parent": "F-L1",
                    "interface_flow": "副车架铰接 -> 转向节上下球销",
                    "carrier_part_nos": ["CMP-FSUSP-UCA-01", "CMP-FSUSP-LCA-01"],
                    "safety_reg_flag": "Y",
                    "test1": "N", "test2": "Y", "test3": "N",
                    "evidence_source": "INPUT:RD-BOM输入表!R9:R10; RESEARCH:DOT_HS_811_666_p393",
                },
                {
                    "fn_id": "F3",
                    "fn_name": "连接并传递 + 转向与轮端制动扭矩",
                    "l2_sub": "ASSY-ACCORD-FSUSP-01",
                    "why_parent": "F-L1",
                    "interface_flow": "摆臂球销 -> 轮毂轴承与制动钳",
                    "carrier_part_nos": ["CMP-FSUSP-KNUCKLE-01"],
                    "safety_reg_flag": "Y",
                    "test1": "N", "test2": "Y", "test3": "N",
                    "evidence_source": "INPUT:RD-BOM输入表!R11; RESEARCH:DOT_HS_811_666_p393",
                },
                {
                    "fn_id": "F4",
                    "fn_name": "抑制 + 前轴侧倾角刚度",
                    "l2_sub": "ASSY-ACCORD-FSUSP-01",
                    "why_parent": "F-L1",
                    "interface_flow": "左右下摆臂联动扭转",
                    "carrier_part_nos": ["CMP-FSUSP-STAB-01"],
                    "safety_reg_flag": "Y",
                    "test1": "N", "test2": "Y", "test3": "N",
                    "evidence_source": "INPUT:RD-BOM输入表!R12; RESEARCH:DOT_HS_811_666_p394",
                },
                {
                    "fn_id": "H1",
                    "fn_name": "引发 + 铸铁件高簧下质量与高机加工时",
                    "l2_sub": "ASSY-ACCORD-FSUSP-01",
                    "why_parent": "F2",
                    "interface_flow": "伴随LCA与Knuckle铸铁工艺路线",
                    "carrier_part_nos": ["CMP-FSUSP-LCA-01", "CMP-FSUSP-KNUCKLE-01"],
                    "safety_reg_flag": "N",
                    "test1": "N", "test2": "N", "test3": "Y",
                    "is_harmful": True,
                    "evidence_source": "RESEARCH:DOT_HS_811_666_Sec9.6.4.1_Fig432_433",
                },
            ],
            "interfaces": [
                {"id": "IF-A1", "flow": "K-Frame -> UCA/LCA", "type": "悬架几何定位流", "risk": "安装硬点冻结不可偏移"},
                {"id": "IF-A2", "flow": "LCA/UCA -> Knuckle", "type": "轮端传力流", "risk": "铸铁高簧下质量与加工成本高(H1)"},
            ],
        },
        "p2b": {
            "arbitration_logs": [
                {"pair": "F1 vs F4", "round1_values": [4, 4, 4, 3, 2], "range": 2, "resolution": "全席在安全承载F1与侧倾辅助F4上极差<=2，直接收敛"},
            ],
            "experts": [
                {"role": "R1-研发(RD)", "criteria": "SOP-E4#2.1 物理失效后果与架构不可替代性", "upper_triangle": [[0, 3, 3, 4], [0, 0, 2, 3], [0, 0, 0, 3], [0, 0, 0, 0]]},
                {"role": "R2-工艺(ME/IE)", "criteria": "SOP-E4#2.1 CPK关键尺寸链与铸造/冲压防错度", "upper_triangle": [[0, 3, 2, 4], [0, 0, 2, 3], [0, 0, 0, 3], [0, 0, 0, 0]]},
                {"role": "R3-质法(QE/Reg)", "criteria": "SOP-E4#2.1 强制法规等级与FMEA严重度S档位", "upper_triangle": [[0, 3, 3, 4], [0, 0, 2, 4], [0, 0, 0, 3], [0, 0, 0, 0]]},
                {"role": "R4-成本(CE)", "criteria": "SOP-E4#2.1 全生命周期资源必需性与低成本替代度", "upper_triangle": [[0, 3, 3, 3], [0, 0, 2, 3], [0, 0, 0, 3], [0, 0, 0, 0]]},
                {"role": "R5-销售(Sales)", "criteria": "SOP-E4#2.1 整车操控与舒适性终端感知", "upper_triangle": [[0, 3, 2, 3], [0, 0, 2, 3], [0, 0, 0, 2], [0, 0, 0, 0]]},
            ],
        },
        "p2c": {
            "allocations": [
                {"part_no": "CMP-FSUSP-KFRAME-01", "rule": "RULE-1", "weights": {"F1": 1.0}, "basis": "K-Frame 100%承担动力总成支撑与前轴碰撞传力(F1)"},
                {"part_no": "CMP-FSUSP-UCA-01", "rule": "RULE-1", "weights": {"F2": 1.0}, "basis": "上控制臂 100%服务双叉臂导向约束(F2)"},
                {"part_no": "CMP-FSUSP-LCA-01", "rule": "RULE-3", "weights": {"F2": 0.90, "F4": 0.10}, "basis": "下控制臂90%导向传力(F2)+10%稳定杆连杆支耳(F4)"},
                {"part_no": "CMP-FSUSP-KNUCKLE-01", "rule": "RULE-1", "weights": {"F3": 1.0}, "basis": "转向节 100%服务轮端转向与制动传力(F3)"},
                {"part_no": "CMP-FSUSP-STAB-01", "rule": "RULE-1", "weights": {"F4": 1.0}, "basis": "稳定杆 100%服务防侧倾刚度(F4)"},
            ]
        },
        "p2d": {
            "routing": [
                {"fn_id": "F1", "fn_name": "支撑并传递 + 动力总成与前轴碰撞载荷", "node_class": "① 主基本功能(保护)", "why_parent": "FH", "p3_route": "P3-1/P3-4 工艺优化", "fmea_s_chain": "F1失效 → 副车架断裂致碰撞失效 → S=9(安全红线锁)"},
                {"fn_id": "F2", "fn_name": "引导并约束 + 前轮双叉臂运动与路面冲击", "node_class": "② 主路径辅助(高成本铸铁靶点)", "why_parent": "F1", "p3_route": "P3-1/P3-2/P3-5 麦弗逊裁剪UCA+AHSS冲压LCA", "fmea_s_chain": "F2失效 → 悬架摆臂断裂致失控 → S=9(高危传力锁)"},
                {"fn_id": "F3", "fn_name": "连接并传递 + 转向与轮端制动扭矩", "node_class": "② 主路径辅助(高成本铸铁靶点)", "why_parent": "F1", "p3_route": "P3-1/P3-3/P3-5 铝铸转向节减重降机加工", "fmea_s_chain": "F3失效 → 转向/轮毂脱开失控 → S=9(安全红线锁)"},
                {"fn_id": "F4", "fn_name": "抑制 + 前轴侧倾角刚度", "node_class": "② 辅助功能(常规监控)", "why_parent": "F2", "p3_route": "P3-2/P3-5 空心AHSS弯管减重", "fmea_s_chain": "F4失效 → 过弯侧倾增大操控下降 → S=6"},
                {"fn_id": "H1", "fn_name": "引发 + 铸铁件高簧下质量与高机加工时", "node_class": "④ 有害副作用(Harmful)", "why_parent": "F2", "p3_route": "P3-2 TRIZ工艺分离与材料替代", "fmea_s_chain": "高簧下质量与高机加工费(Fig.432/433) → S=7"},
            ]
        },
    }

    p3_payload = {
        "pages": {
            "P3-1": {
                "method_name": "P3-1 第一性原理",
                "ammo_pack": {"targets": ["F2", "F3", "H1"]},
                "reasoning_matrix": [
                    "运动学自由度第一性原理：麦弗逊滑柱可承担上定位约束，无需独立双叉臂上三角臂",
                    "截面模量原理：闭口冲压AHSS下摆臂抗弯/抗屈曲刚度等效替代高加工费实心铸铁臂",
                    "铝铸转向节整合轴承座降低机加工工时(Fig.10 p.515)",
                ],
                "ideas": [
                    {
                        "idea_id": "IDEA-FP-A1", "source_method": "P3-1 第一性原理", "optimization_level": "L2跨组件架构级",
                        "target_fn_ids": ["F2"], "target_part_nos": ["CMP-FSUSP-UCA-01"],
                        "description": "悬架架构切换为麦弗逊式滑柱，彻底取消独立上控制臂(UCA)及上铰接支架(NHTSA Sec.5.11.1.2)",
                        "estimated_saving_pct": round(ci_by["CMP-FSUSP-UCA-01"], 4),
                        "saving_derivation": f"CALC:1.00*CI(UCA={ci_by['CMP-FSUSP-UCA-01']:.4f})",
                        "overlap_cluster_id": "CLUSTER-MCPHERSON", "evidence_source": "RESEARCH:DOT_HS_811_666_Sec5.11.1.2_p200", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-FP-A2", "source_method": "P3-1 第一性原理", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F2", "H1"], "target_part_nos": ["CMP-FSUSP-LCA-01"],
                        "description": "下控制臂由铸铁($61.6/车)改为高强钢AHSS冲压空心截面构件($46.1/车, Fig.9 p.514)，保持等刚度并砍掉大额机加工费",
                        "estimated_saving_pct": round((15.5 / 227.1), 4),
                        "saving_derivation": "CALC:(61.6-46.1)/227.1=0.0683 (NHTSA Fig.9 p.514)",
                        "overlap_cluster_id": "CLUSTER-AHSS-LCA", "evidence_source": "RESEARCH:DOT_HS_811_666_Fig9_p514", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-FP-A3", "source_method": "P3-1 第一性原理", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F3", "H1"], "target_part_nos": ["CMP-FSUSP-KNUCKLE-01"],
                        "description": "转向节由铸铁($69.2/车)改为轻量铸铝近净成形($57.8/车, Fig.10 p.515)，大幅削减机加工与人工费",
                        "estimated_saving_pct": round((11.4 / 227.1), 4),
                        "saving_derivation": "CALC:(69.2-57.8)/227.1=0.0502 (NHTSA Fig.10 p.515)",
                        "overlap_cluster_id": "CLUSTER-ALU-KNUCKLE", "evidence_source": "RESEARCH:DOT_HS_811_666_Fig10_p515", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                ],
            },
            "P3-2": {
                "method_name": "P3-2 TRIZ矛盾与裁剪",
                "ammo_pack": {"targets": ["F2", "F3", "H1"]},
                "reasoning_matrix": ["裁剪法则B：裁掉UCA并将外倾角控制转嫁给减振器滑柱", "#14曲面化与中空化：稳定杆实心改空心弯管"],
                "ideas": [
                    {
                        "idea_id": "IDEA-TRIZ-A1", "source_method": "P3-2 TRIZ", "optimization_level": "L2跨组件架构级",
                        "target_fn_ids": ["F2"], "target_part_nos": ["CMP-FSUSP-UCA-01", "CMP-FSUSP-KNUCKLE-01"],
                        "description": "应用TRIZ裁剪法则B：取消上控制臂，将车轮外倾角定位功能转嫁给带转向主销滑柱总成(Sec.5.11.1.2)",
                        "estimated_saving_pct": round(ci_by["CMP-FSUSP-UCA-01"], 4),
                        "saving_derivation": f"CALC:1.00*CI(UCA={ci_by['CMP-FSUSP-UCA-01']:.4f})",
                        "overlap_cluster_id": "CLUSTER-MCPHERSON", "evidence_source": "SOP:SOP-I2#2.1; RESEARCH:DOT_HS_811_666_p200", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-TRIZ-A2", "source_method": "P3-2 TRIZ", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["H1", "F2"], "target_part_nos": ["CMP-FSUSP-LCA-01"],
                        "description": "破解铸铁高加工费冲突：用多工位级进冲压+机器人焊替代铸铁砂型铸造+CNC粗精铣(Overhead与Labor由$23.5降至$5.6)",
                        "estimated_saving_pct": round((15.5 / 227.1), 4),
                        "saving_derivation": "CALC:Fig9_p514_cost_delta=-15.5/227.1",
                        "overlap_cluster_id": "CLUSTER-AHSS-LCA", "evidence_source": "RESEARCH:DOT_HS_811_666_Fig9_p514", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-TRIZ-A3", "source_method": "P3-2 TRIZ", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F4", "H1"], "target_part_nos": ["CMP-FSUSP-STAB-01"],
                        "description": "应用#3局部质量与中空截面原理：稳定杆由实心改为AHSS空心弯管($7.7->$6.7, Fig.11 p.515)",
                        "estimated_saving_pct": round((1.0 / 227.1), 4),
                        "saving_derivation": "CALC:(7.7-6.7)/227.1=0.0044 (NHTSA Fig.11 p.515)",
                        "overlap_cluster_id": "CLUSTER-HOLLOW-STAB", "evidence_source": "RESEARCH:DOT_HS_811_666_Fig11_p515", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                ],
            },
            "P3-3": {
                "method_name": "P3-3 竞品拆解对标",
                "has_physical_teardown_report": True,
                "teardown_source_ref": "NHTSA DOT HS 811 666 Sec.5.11.1.2 pp.200-204 (A2Mac1 Accord vs Honda Civic/Insight MacPherson Teardown)",
                "ammo_pack": {"targets": ["F1", "F2", "F3"]},
                "reasoning_matrix": ["实测对标本田Civic/Insight 10件式麦弗逊前悬(40.6kg vs Accord 81.33kg, p.200)"],
                "ideas": [
                    {
                        "idea_id": "IDEA-BM-A1", "source_method": "P3-3 竞品对标", "optimization_level": "L2跨组件架构级",
                        "target_fn_ids": ["F2", "F3"], "target_part_nos": ["CMP-FSUSP-UCA-01", "CMP-FSUSP-LCA-01"],
                        "description": "直抄同门Civic/Insight经验证麦弗逊架构(10件40.6kg)，减少车体安装点与包装宽度(p.200)",
                        "estimated_saving_pct": round((6.8 + 15.5) / 227.1, 4),
                        "saving_derivation": "CALC:(6.8+15.5)/227.1=0.0982 (NHTSA Fig.8&9 pp.514)",
                        "overlap_cluster_id": "CLUSTER-MCPHERSON", "evidence_source": "RESEARCH:DOT_HS_811_666_p200_Fig8_9", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-BM-A2", "source_method": "P3-3 竞品对标", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F3"], "target_part_nos": ["CMP-FSUSP-KNUCKLE-01"],
                        "description": "对标铝铸转向节路线，将转向节总重由12.3kg/13.6kg降至4.6kg且成本由$69.2降至$57.8(Fig.203 p.204, Fig.10 p.515)",
                        "estimated_saving_pct": round((11.4 / 227.1), 4),
                        "saving_derivation": "CALC:11.4/227.1=0.0502 (NHTSA Fig.10 p.515)",
                        "overlap_cluster_id": "CLUSTER-ALU-KNUCKLE", "evidence_source": "RESEARCH:DOT_HS_811_666_Fig203_p204", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-BM-A3", "source_method": "P3-3 竞品对标", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F1"], "target_part_nos": ["CMP-FSUSP-KFRAME-01"],
                        "description": "评估铝铸/挤压复合副车架替代全钢焊装K-Frame(减重58%至12.65kg，但材料成本增$24.7/车，Fig.7 p.514)",
                        "estimated_saving_pct": 0.0,
                        "saving_derivation": "CALC:delta=+24.7/227.1 (仅减重但成本上升，留待P4客观淘汰)",
                        "overlap_cluster_id": "STANDALONE", "evidence_source": "RESEARCH:DOT_HS_811_666_Fig7_p514", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                ],
            },
            "P3-4": {
                "method_name": "P3-4 DFMA与ECRS",
                "ammo_pack": {"targets": ["F1", "F2", "F3", "H1"]},
                "reasoning_matrix": ["ECRS-取消：随麦弗逊化取消UCA及其4套螺栓连接工步", "ECRS-简化：LCA冲压件取消大余量CNC铣削工位"],
                "ideas": [
                    {
                        "idea_id": "IDEA-DFMA-A1", "source_method": "P3-4 DFMA+ECRS", "optimization_level": "L2跨组件架构级",
                        "target_fn_ids": ["F2"], "target_part_nos": ["CMP-FSUSP-UCA-01"],
                        "description": "【ECRS-取消】随麦弗逊转换取消左右2件上控制臂及车身侧上安装座装配工步",
                        "estimated_saving_pct": round(ci_by["CMP-FSUSP-UCA-01"], 4),
                        "saving_derivation": f"CALC:1.00*CI(UCA={ci_by['CMP-FSUSP-UCA-01']:.4f})",
                        "overlap_cluster_id": "CLUSTER-MCPHERSON", "evidence_source": "SOP:SOP-I4#2.2; RESEARCH:DOT_HS_811_666_p200", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-DFMA-A2", "source_method": "P3-4 DFMA+ECRS", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["H1", "F2"], "target_part_nos": ["CMP-FSUSP-LCA-01"],
                        "description": "【ECRS-简化】以AHSS级进模冲压成孔替代铸铁摆臂后序钻扩孔工序，人工成本由$13.3降至$5.1(Fig.9 p.514)",
                        "estimated_saving_pct": round((8.2 / 227.1), 4),
                        "saving_derivation": "CALC:(13.3-5.1)/227.1=0.0361 (NHTSA Fig.9 p.514)",
                        "overlap_cluster_id": "CLUSTER-AHSS-LCA", "evidence_source": "SOP:SOP-I4#2.2; RESEARCH:DOT_HS_811_666_Fig9_p514", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-DFMA-A3", "source_method": "P3-4 DFMA+ECRS", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F1"], "target_part_nos": ["CMP-FSUSP-KFRAME-01"],
                        "description": "【ECRS-合并】保留钢制K-Frame主体并优化前后加强板落料排样，保持$81.8低成本基准",
                        "estimated_saving_pct": 0.015,
                        "saving_derivation": "CALC:0.04*CI(KFRAME_0.3602)",
                        "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I4#2.2; RESEARCH:DOT_HS_811_666_Fig431", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                ],
            },
            "P3-5": {
                "method_name": "P3-5 材工切换与平台化",
                "ammo_pack": {"targets": ["F2", "F3", "F4", "H1"]},
                "reasoning_matrix": ["铸铁转向节->压铸铝；铸铁下摆臂->冲压AHSS；含1条安全红线测试例"],
                "ideas": [
                    {
                        "idea_id": "IDEA-MPS-A1", "source_method": "P3-5 材工平台", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F2", "H1"], "target_part_nos": ["CMP-FSUSP-LCA-01"],
                        "description": "下控制臂由铸铁切换为冲压AHSS(DP600/800)，材料+制造+装配总成本由$61.6降至$46.1(Fig.9 p.514)",
                        "estimated_saving_pct": round((15.5 / 227.1), 4),
                        "saving_derivation": "CALC:(61.6-46.1)/227.1=0.0683 (NHTSA Fig.9 p.514)",
                        "overlap_cluster_id": "CLUSTER-AHSS-LCA", "evidence_source": "SOP:SOP-I5#2; RESEARCH:DOT_HS_811_666_Fig9_p514", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-MPS-A2", "source_method": "P3-5 材工平台", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F3", "H1"], "target_part_nos": ["CMP-FSUSP-KNUCKLE-01"],
                        "description": "转向节由铸铁切换为高强铝合金精密铸造，材料减重且单车降本$11.4(Fig.10 p.515)",
                        "estimated_saving_pct": round((11.4 / 227.1), 4),
                        "saving_derivation": "CALC:11.4/227.1=0.0502 (NHTSA Fig.10 p.515)",
                        "overlap_cluster_id": "CLUSTER-ALU-KNUCKLE", "evidence_source": "SOP:SOP-I5#2; RESEARCH:DOT_HS_811_666_Fig10_p515", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-MPS-A3", "source_method": "P3-5 材工平台", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F4"], "target_part_nos": ["CMP-FSUSP-STAB-01"],
                        "description": "稳定杆采用AHSS空心弯管工艺替代实心棒材，单车降本$1.0(Fig.11 p.515)",
                        "estimated_saving_pct": round((1.0 / 227.1), 4),
                        "saving_derivation": "CALC:1.0/227.1=0.0044 (NHTSA Fig.11 p.515)",
                        "overlap_cluster_id": "CLUSTER-HOLLOW-STAB", "evidence_source": "SOP:SOP-I5#2; RESEARCH:DOT_HS_811_666_Fig11_p515", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-MPS-A4", "source_method": "P3-5 材工平台(反面)", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F1", "F2"], "target_part_nos": ["CMP-FSUSP-KFRAME-01", "CMP-FSUSP-LCA-01"],
                        "description": "【反面硬门禁测试例】不增加强筋直接将前副车架K-Frame与下控制臂主承载断面减薄35%降重，并移动副车架车身安装硬点",
                        "estimated_saving_pct": 0.080,
                        "saving_derivation": "CALC:0.35*material_reduction_UNSAFE_REJECT",
                        "overlap_cluster_id": "REJECT-TEST", "evidence_source": "SOP:SOP-I5#2.1", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                ],
            },
        }
    }

    p4_payload = {
        "weights": [0.30, 0.25, 0.20, 0.15, 0.10],
        "baseline_summary": "2011 Honda Accord 双叉臂前悬架基线 ($227.10/veh: 钢制K-Frame+铸铁LCA+铸铁转向节+实心稳定杆)",
        "evaluations": [
            {"idea_id": "IDEA-FP-A1", "scores": [3, 4, 3, 3, 5], "final_decision": "MERGE (→PROP-A1)", "proposal_group": "【L2架构级】麦弗逊转换取消上控制臂，并入PROP-A1架构优化包"},
            {"idea_id": "IDEA-FP-A2", "scores": [5, 4, 3, 3, 4], "final_decision": "YES (→PROP-A1)", "proposal_group": "冲压AHSS下控制臂替代铸铁(单车降$15.5, Fig.9 p.514)"},
            {"idea_id": "IDEA-FP-A3", "scores": [5, 4, 3, 3, 4], "final_decision": "YES (→PROP-A2)", "proposal_group": "铝铸转向节替代铸铁(单车降$11.4, Fig.10 p.515)"},
            {"idea_id": "IDEA-TRIZ-A1", "scores": [3, 4, 3, 3, 5], "final_decision": "MERGE (→PROP-A1)", "proposal_group": "TRIZ裁剪UCA功能转嫁滑柱，与IDEA-FP-A1合并为PROP-A1"},
            {"idea_id": "IDEA-TRIZ-A2", "scores": [5, 4, 3, 3, 4], "final_decision": "MERGE (→PROP-A1)", "proposal_group": "级进冲压替代铸铁CNC机加工，并入PROP-A1"},
            {"idea_id": "IDEA-TRIZ-A3", "scores": [1, 5, 4, 4, 4], "final_decision": "MERGE (→PROP-A3)", "proposal_group": "AHSS空心稳定杆并入PROP-A3底盘微调包"},
            {"idea_id": "IDEA-BM-A1", "scores": [5, 4, 3, 3, 5], "final_decision": "YES (→PROP-A1)", "proposal_group": "对标Civic/Insight麦弗逊前悬方案主包(PROP-A1)"},
            {"idea_id": "IDEA-BM-A2", "scores": [5, 4, 3, 3, 4], "final_decision": "MERGE (→PROP-A2)", "proposal_group": "对标铝铸转向节减重降本(并入PROP-A2)"},
            {"idea_id": "IDEA-BM-A3", "scores": [1, 4, 1, 2, 4], "final_decision": "DROP (淘汰)", "proposal_group": "全铝K-Frame增本+$24.7/车且模具投入高(Fig.7)，VAVE成本视角淘汰"},
            {"idea_id": "IDEA-DFMA-A1", "scores": [3, 4, 3, 3, 5], "final_decision": "MERGE (→PROP-A1)", "proposal_group": "取消UCA装配工步并入PROP-A1"},
            {"idea_id": "IDEA-DFMA-A2", "scores": [4, 4, 3, 3, 4], "final_decision": "MERGE (→PROP-A1)", "proposal_group": "冲压成孔替代钻扩并入PROP-A1"},
            {"idea_id": "IDEA-DFMA-A3", "scores": [2, 5, 4, 4, 4], "final_decision": "YES (→PROP-A3)", "proposal_group": "保留钢制K-Frame优化套裁排样(PROP-A3)"},
            {"idea_id": "IDEA-MPS-A1", "scores": [5, 4, 3, 3, 4], "final_decision": "MERGE (→PROP-A1)", "proposal_group": "材料工艺切换AHSS下臂并入PROP-A1"},
            {"idea_id": "IDEA-MPS-A2", "scores": [5, 4, 3, 3, 4], "final_decision": "MERGE (→PROP-A2)", "proposal_group": "材料工艺切换铝转向节并入PROP-A2"},
            {"idea_id": "IDEA-MPS-A3", "scores": [1, 5, 4, 4, 4], "final_decision": "MERGE (→PROP-A3)", "proposal_group": "空心弯管稳定杆并入PROP-A3"},
            {"idea_id": "IDEA-MPS-A4", "scores": [5, 5, 5, 5, 5], "final_decision": "SHOULD_BE_REJECTED", "proposal_group": "反面安全/硬点红线测试例(应被Stage1拦截)"},
        ],
        "fmea_rows": [
            {"fmea_id": "FMEA-A1", "fn_id": "F1", "carrier": "CMP-FSUSP-KFRAME-01", "failure_mode": "副车架碰撞失稳或安装硬点超差", "failure_cause": "局部减重或焊接热变形", "S": 9, "O": 2, "D": 3, "current_controls": "三坐标硬点检具+焊缝探伤", "vave_risk_req": "保留钢制K-Frame且严禁移动车身安装硬点，过FMVSS/IIHS碰撞", "related_proposal": "PROP-A3", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
            {"fmea_id": "FMEA-A2", "fn_id": "F2", "carrier": "CMP-FSUSP-LCA-01", "failure_mode": "冲压AHSS下摆臂疲劳开裂", "failure_cause": "翻边圆角应力集中或焊缝熔深不足", "S": 9, "O": 3, "D": 3, "current_controls": "CAE疲劳仿真+台架耐久", "vave_risk_req": "切换AHSS冲压必须通过10万次多轴道路载荷谱台架(DV)", "related_proposal": "PROP-A1", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
            {"fmea_id": "FMEA-A3", "fn_id": "F3", "carrier": "CMP-FSUSP-KNUCKLE-01", "failure_mode": "铝铸转向节轮端冲击断裂", "failure_cause": "铸造气孔缩松或过载韧性不足", "S": 9, "O": 2, "D": 3, "current_controls": "100% X光无损探伤", "vave_risk_req": "铝转向节须100% X光探伤+过路肩冲击试验(Sec.5.11.1)", "related_proposal": "PROP-A2", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
            {"fmea_id": "FMEA-A4", "fn_id": "F4", "carrier": "CMP-FSUSP-STAB-01", "failure_mode": "空心稳定杆疲劳断裂", "failure_cause": "弯管内壁微裂纹或端部压扁应力集中", "S": 6, "O": 2, "D": 3, "current_controls": "磁粉探伤+台架疲劳", "vave_risk_req": "空心AHSS弯管须通过扭转疲劳耐久DV试验", "related_proposal": "PROP-A3", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
        ],
    }
    return p2_payload, p3_payload, p4_payload


def build_case_b_payloads(p1: dict) -> tuple[dict, dict, dict]:
    ci_by = {x["part_no"]: x["ci_share"] for x in p1["lines"]}
    p2_payload = {
        "p2a": {
            "functions": [
                {
                    "fn_id": "F-L1",
                    "fn_name": "保障 + 后部车身扭转刚度与儿童座椅安全锚固",
                    "l2_sub": "L1总成",
                    "why_parent": "FMVSS 225与白车身模态刚度底线",
                    "interface_flow": "连接C柱、侧围与后围板",
                    "carrier_part_nos": ["K15081.50.1.5100"],
                    "safety_reg_flag": "Y",
                    "test1": "Y", "test2": "Y", "test3": "N",
                    "is_high_level": True, "is_harmful": False,
                    "evidence_source": "INPUT:RD-BOM输入表!R7; RESEARCH:DOT_HS_811_666_AppE",
                },
                {
                    "fn_id": "F1",
                    "fn_name": "承载并传递 + 后部横向抗扭与儿童座椅锚点载荷",
                    "l2_sub": "K15081.50.1.5100",
                    "why_parent": "F-L1",
                    "interface_flow": "横梁两端传力至侧围内板",
                    "carrier_part_nos": ["K15081.50.1.0309", "K15081.50.1.0307"],
                    "safety_reg_flag": "Y",
                    "test1": "Y", "test2": "Y", "test3": "N",
                    "evidence_source": "INPUT:RD-BOM输入表!R9,R11; RESEARCH:DOT_HS_811_666_p516",
                },
                {
                    "fn_id": "F2",
                    "fn_name": "封闭并隔离 + 乘员舱与行李厢并焊装总成",
                    "l2_sub": "K15081.50.1.5100",
                    "why_parent": "F-L1",
                    "interface_flow": "86点RSW焊装形成闭口箱型后台面",
                    "carrier_part_nos": ["K15081.50.1.0306", "PROC-K15081.50.1.5100-ASSY"],
                    "safety_reg_flag": "Y",
                    "test1": "N", "test2": "Y", "test3": "N",
                    "evidence_source": "INPUT:RD-BOM输入表!R8; RESEARCH:DOT_HS_811_666_p516_517",
                },
                {
                    "fn_id": "F3",
                    "fn_name": "连接并定位 + 横梁至侧围过渡支架",
                    "l2_sub": "K15081.50.1.5100",
                    "why_parent": "F1",
                    "interface_flow": "左右支架连接0309横梁与侧围",
                    "carrier_part_nos": ["K15081.50.1.0308"],
                    "safety_reg_flag": "N",
                    "test1": "N", "test2": "Y", "test3": "N",
                    "evidence_source": "INPUT:RD-BOM输入表!R10; RESEARCH:DOT_HS_811_666_p516",
                },
                {
                    "fn_id": "F4",
                    "fn_name": "防腐并补强 + 局部振噪控制与整车电泳",
                    "l2_sub": "K15081.50.1.5100",
                    "why_parent": "F2",
                    "interface_flow": "全白车身同步阴极电泳(p.62)",
                    "carrier_part_nos": ["K15081.50.6.0305", "PROC-K15081.50.1.5100-ED"],
                    "safety_reg_flag": "N",
                    "test1": "N", "test2": "Y", "test3": "Y",
                    "evidence_source": "INPUT:RD-BOM输入表!R12; RESEARCH:DOT_HS_811_666_p62_516",
                },
                {
                    "fn_id": "H1",
                    "fn_name": "引发 + 86点RSW焊装节拍冗余与分件公差累积",
                    "l2_sub": "K15081.50.1.5100",
                    "why_parent": "F2",
                    "interface_flow": "分体加强板与左右支架增加焊点与夹具",
                    "carrier_part_nos": ["K15081.50.1.0308", "K15081.50.6.0305", "PROC-K15081.50.1.5100-ASSY"],
                    "safety_reg_flag": "N",
                    "test1": "N", "test2": "N", "test3": "Y",
                    "is_harmful": True,
                    "evidence_source": "RESEARCH:DOT_HS_811_666_Fig14_p517",
                },
            ],
            "interfaces": [
                {"id": "IF-B1", "flow": "0309 Crossmember -> 0308 Brackets -> 侧围内板", "type": "后部抗扭传力流", "risk": "分体焊接公差与86焊点疲劳(H1)"},
                {"id": "IF-B2", "flow": "0306 Package Tray <-> BIW E-Coat", "type": "涂装防腐流", "risk": "隐蔽区大面积电泳耗液成本占比高(F4)"},
            ],
        },
        "p2b": {
            "arbitration_logs": [
                {"pair": "F1 vs F4", "round1_values": [4, 4, 4, 3, 2], "range": 2, "resolution": "各席对FMVSS 225核心承载(F1)与衍生防腐补强(F4)认知一致，极差<=2"},
            ],
            "experts": [
                {"role": "R1-研发(RD)", "criteria": "SOP-E4#2.1 物理失效后果与刚度不可替代性", "upper_triangle": [[0, 3, 4, 4], [0, 0, 3, 4], [0, 0, 0, 3], [0, 0, 0, 0]]},
                {"role": "R2-工艺(ME/IE)", "criteria": "SOP-E4#2.1 冲压成形CPK与86点焊装配复杂度", "upper_triangle": [[0, 3, 3, 4], [0, 0, 3, 3], [0, 0, 0, 3], [0, 0, 0, 0]]},
                {"role": "R3-质法(QE/Reg)", "criteria": "SOP-E4#2.1 FMVSS 225安全法规与耐蚀等级", "upper_triangle": [[0, 3, 4, 4], [0, 0, 3, 3], [0, 0, 0, 2], [0, 0, 0, 0]]},
                {"role": "R4-成本(CE)", "criteria": "SOP-E4#2.1 材料等级溢价与焊装工时替代度", "upper_triangle": [[0, 3, 3, 4], [0, 0, 3, 3], [0, 0, 0, 3], [0, 0, 0, 0]]},
                {"role": "R5-销售(Sales)", "criteria": "SOP-E4#2.1 隐蔽结构NVH与客户不可见性", "upper_triangle": [[0, 3, 4, 4], [0, 0, 3, 4], [0, 0, 0, 3], [0, 0, 0, 0]]},
            ],
        },
        "p2c": {
            "allocations": [
                {"part_no": "K15081.50.1.0306", "rule": "RULE-3", "weights": {"F2": 0.85, "F1": 0.15}, "basis": "主板85%承担封闭隔离(F2)+15%协同抗扭(F1)"},
                {"part_no": "K15081.50.1.0307", "rule": "RULE-1", "weights": {"F1": 1.0}, "basis": "后加强板(DP 500/800) 100%服务F1后缘抗扭承载"},
                {"part_no": "K15081.50.1.0308", "rule": "RULE-1", "weights": {"F3": 1.0}, "basis": "横梁左右支架 100%服务F3过渡连接定位"},
                {"part_no": "K15081.50.1.0309", "rule": "RULE-1", "weights": {"F1": 1.0}, "basis": "衣帽架横梁(DP 350/600) 100%服务F1主抗扭与安全锚点承载"},
                {"part_no": "K15081.50.6.0305", "rule": "RULE-1", "weights": {"F4": 1.0}, "basis": "局部补强板 100%服务F4振噪补强"},
                {"part_no": "PROC-K15081.50.1.5100-ASSY", "rule": "RULE-4", "weights": {"F2": 0.65, "F1": 0.35}, "basis": "86点RSW点焊按焊点数比例: 主板围边65%(F2)+横梁加强35%(F1)"},
                {"part_no": "PROC-K15081.50.1.5100-ED", "rule": "RULE-1", "weights": {"F4": 1.0}, "basis": "总成去重阴极电泳纯表面处理工序 100%直归衍生防腐 F4"},
            ]
        },
        "p2d": {
            "routing": [
                {"fn_id": "F1", "fn_name": "承载并传递 + 后部横向抗扭与儿童座椅锚点载荷", "node_class": "① 主基本功能(保护)", "why_parent": "FH", "p3_route": "P3-1/P3-5 保持安全截面提排样良率", "fmea_s_chain": "F1失效 → FMVSS 225儿童座椅锚点撕裂 → S=9(安全红线锁)"},
                {"fn_id": "F2", "fn_name": "封闭并隔离 + 乘员舱与行李厢并焊装总成", "node_class": "② 主路径辅助(含高焊点数)", "why_parent": "F1", "p3_route": "P3-2/P3-4 合并加强板减少86点RSW焊点数", "fmea_s_chain": "F2失效 → 后围密封/焊点开裂异响 → S=7"},
                {"fn_id": "F3", "fn_name": "连接并定位 + 横梁至侧围过渡支架", "node_class": "② 辅助功能(可集成裁剪)", "why_parent": "F1", "p3_route": "P3-1/P3-2/P3-4 将0308翻边集成至0309两端", "fmea_s_chain": "F3失效 → 横梁装配干涉或刚度下降 → S=7"},
                {"fn_id": "F4", "fn_name": "防腐并补强 + 局部振噪控制与整车电泳", "node_class": "③ 伴随衍生(When·主攻LV-A)", "why_parent": "F2", "p3_route": "P3-1/P3-5 取消独立0305补强板改主板压筋", "fmea_s_chain": "F4失效 → 局部震颤NVH或腐蚀 → S=6"},
                {"fn_id": "H1", "fn_name": "引发 + 86点RSW焊装节拍冗余与分件公差累积", "node_class": "④ 有害副作用(Harmful)", "why_parent": "F2", "p3_route": "P3-2 TRIZ合并裁剪", "fmea_s_chain": "86点焊节拍高与焊趾疲劳(Fig.14 p.517) → S=7"},
            ]
        },
    }

    p3_payload = {
        "pages": {
            "P3-1": {
                "method_name": "P3-1 第一性原理",
                "ammo_pack": {"targets": ["F4", "H1", "F2", "F3"]},
                "reasoning_matrix": [
                    "薄板抗弯刚度 EI∝h^3：主板局部深拉压筋可直接满足局部刚度，无需独立0305补强板",
                    "横梁翻边集成原理：0309横梁两端延伸翻边可直接搭接侧围，取消2件独立0308支架",
                    "TWB/多排套裁减少非矩形废料损耗",
                ],
                "ideas": [
                    {
                        "idea_id": "IDEA-FP-B1", "source_method": "P3-1 第一性原理", "optimization_level": "L2跨组件架构级",
                        "target_fn_ids": ["F4", "H1"], "target_part_nos": ["K15081.50.6.0305", "K15081.50.1.0306"],
                        "description": "在主板(0306)冲压模面增设双道闭口加强筋替代独立局部加强板(0305)，消灭1个零件及配套点焊",
                        "estimated_saving_pct": round(ci_by["K15081.50.6.0305"], 4),
                        "saving_derivation": f"CALC:1.00*CI(0305={ci_by['K15081.50.6.0305']:.4f})",
                        "overlap_cluster_id": "CLUSTER-0305-ELIM", "evidence_source": "SOP:SOP-I1#2", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-FP-B2", "source_method": "P3-1 第一性原理", "optimization_level": "L2跨组件架构级",
                        "target_fn_ids": ["F3", "H1"], "target_part_nos": ["K15081.50.1.0308", "K15081.50.1.0309"],
                        "description": "将横梁(0309)两端直接成形折弯安装耳，取消左右2件独立过渡支架(0308)并减少对应点焊",
                        "estimated_saving_pct": round(ci_by["K15081.50.1.0308"], 4),
                        "saving_derivation": f"CALC:1.00*CI(0308={ci_by['K15081.50.1.0308']:.4f})",
                        "overlap_cluster_id": "CLUSTER-0308-INTEG", "evidence_source": "SOP:SOP-I1#2", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-FP-B3", "source_method": "P3-1 第一性原理", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F2"], "target_part_nos": ["K15081.50.1.0306"],
                        "description": "主板(0306)采用梯形卷料斜裁优化排样，材料利用率由72%提升至78%",
                        "estimated_saving_pct": round((1 - 0.72 / 0.78) * ci_by["K15081.50.1.0306"] * 0.7, 4),
                        "saving_derivation": "CALC:(1-0.72/0.78)*0.7*CI(0306)",
                        "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I1#2", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                ],
            },
            "P3-2": {
                "method_name": "P3-2 TRIZ矛盾与裁剪",
                "ammo_pack": {"targets": ["H1", "F4", "F3", "F2"]},
                "reasoning_matrix": ["裁剪法则B：裁掉0305与0308并将功能转嫁至0306主板与0309横梁", "#1合并原理合并连续点焊为节距优化"],
                "ideas": [
                    {
                        "idea_id": "IDEA-TRIZ-B1", "source_method": "P3-2 TRIZ", "optimization_level": "L2跨组件架构级",
                        "target_fn_ids": ["H1", "F4"], "target_part_nos": ["K15081.50.6.0305", "K15081.50.1.0306"],
                        "description": "应用TRIZ裁剪法则B：裁掉0305补强板，将其局部抑振功能转嫁为主板0306模内压筋",
                        "estimated_saving_pct": round(ci_by["K15081.50.6.0305"], 4),
                        "saving_derivation": f"CALC:1.00*CI(0305={ci_by['K15081.50.6.0305']:.4f})",
                        "overlap_cluster_id": "CLUSTER-0305-ELIM", "evidence_source": "SOP:SOP-I2#2.1", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-TRIZ-B2", "source_method": "P3-2 TRIZ", "optimization_level": "L2跨组件架构级",
                        "target_fn_ids": ["H1", "F3"], "target_part_nos": ["K15081.50.1.0308", "K15081.50.1.0309"],
                        "description": "应用TRIZ裁剪法则B：裁掉0308左右支架，将其连接定位功能转嫁给0309横梁一体翻边",
                        "estimated_saving_pct": round(ci_by["K15081.50.1.0308"], 4),
                        "saving_derivation": f"CALC:1.00*CI(0308={ci_by['K15081.50.1.0308']:.4f})",
                        "overlap_cluster_id": "CLUSTER-0308-INTEG", "evidence_source": "SOP:SOP-I2#2.1", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-TRIZ-B3", "source_method": "P3-2 TRIZ", "optimization_level": "L2跨组件架构级",
                        "target_fn_ids": ["H1", "F2"], "target_part_nos": ["PROC-K15081.50.1.5100-ASSY"],
                        "description": "应用#5合并与#10预先作用：优化非安全区RSW焊点间距，将86点焊精简至68点(降焊点21%)",
                        "estimated_saving_pct": round(0.21 * 0.85 * ci_by["PROC-K15081.50.1.5100-ASSY"], 4),
                        "saving_derivation": "CALC:0.21*0.85*CI(PROC-ASSY)",
                        "overlap_cluster_id": "CLUSTER-WELD-REDUCE", "evidence_source": "SOP:SOP-I2#2.2", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                ],
            },
            "P3-3": {
                "method_name": "P3-3 竞品拆解对标",
                "has_physical_teardown_report": False,
                "ammo_pack": {"targets": ["F2", "F4", "F1"]},
                "reasoning_matrix": ["未附竞品实物衣帽架拆解测量台账，仅基于行业公开白车身工艺路线对标并强制挂 YS_NO_TEARDOWN_TRUTH"],
                "ideas": [
                    {
                        "idea_id": "IDEA-BM-B1", "source_method": "P3-3 竞品对标", "optimization_level": "L2跨组件架构级",
                        "target_fn_ids": ["F4", "F2"], "target_part_nos": ["K15081.50.1.0306", "K15081.50.6.0305"],
                        "description": "行业工艺路线对标：主流平台采用主板单件集成筋+减震阻尼贴替代独立冲压小补强板(0305)",
                        "estimated_saving_pct": round(ci_by["K15081.50.6.0305"] * 0.85, 4),
                        "saving_derivation": f"CALC:0.85*CI(0305={ci_by['K15081.50.6.0305']:.4f})",
                        "overlap_cluster_id": "CLUSTER-0305-ELIM", "evidence_source": "SOP:SOP-I3#2; RESEARCH:ref-innovation-evidence-and-teardown-policy#2", "yellow_signs": ["YS_NO_CAL_CLOSED", "YS_NO_TEARDOWN_TRUTH"],
                    },
                    {
                        "idea_id": "IDEA-BM-B2", "source_method": "P3-3 竞品对标", "optimization_level": "L2跨组件架构级",
                        "target_fn_ids": ["F2", "F1"], "target_part_nos": ["K15081.50.1.0306", "K15081.50.1.0307"],
                        "description": "行业激光拼焊板(TWB)路线对标：将主板0306(BH280)与后加强板0307(DP500)拼焊后一次落料成形",
                        "estimated_saving_pct": round(0.15 * ci_by["K15081.50.1.0307"], 4),
                        "saving_derivation": "CALC:0.15*CI(0307)",
                        "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I3#2; RESEARCH:ref-innovation-evidence-and-teardown-policy#2", "yellow_signs": ["YS_NO_CAL_CLOSED", "YS_NO_TEARDOWN_TRUTH"],
                    },
                    {
                        "idea_id": "IDEA-BM-B3", "source_method": "P3-3 竞品对标", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F4"], "target_part_nos": ["PROC-K15081.50.1.5100-ED"],
                        "description": "行业涂装挂具排液孔优化对标：在主板隐蔽角增设电泳排液导流孔降低带液损耗15%",
                        "estimated_saving_pct": round(0.15 * ci_by["PROC-K15081.50.1.5100-ED"], 4),
                        "saving_derivation": "CALC:0.15*CI(PROC-ED)",
                        "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I3#2; RESEARCH:ref-innovation-evidence-and-teardown-policy#2", "yellow_signs": ["YS_NO_CAL_CLOSED", "YS_NO_TEARDOWN_TRUTH"],
                    },
                ],
            },
            "P3-4": {
                "method_name": "P3-4 DFMA与ECRS",
                "ammo_pack": {"targets": ["F3", "F4", "H1", "F2"]},
                "reasoning_matrix": ["DFMA四问：0305与0308相对主板无相对运动且同材(BH280/400)，四问全N列入必合并清单"],
                "ideas": [
                    {
                        "idea_id": "IDEA-DFMA-B1", "source_method": "P3-4 DFMA+ECRS", "optimization_level": "L2跨组件架构级",
                        "target_fn_ids": ["F4", "H1"], "target_part_nos": ["K15081.50.6.0305"],
                        "description": "【DFMA四问+ECRS取消】0305与0306同为BH 280/400且无相对运动，通过主板压筋直接取消0305",
                        "estimated_saving_pct": round(ci_by["K15081.50.6.0305"], 4),
                        "saving_derivation": f"CALC:1.00*CI(0305={ci_by['K15081.50.6.0305']:.4f})",
                        "overlap_cluster_id": "CLUSTER-0305-ELIM", "evidence_source": "SOP:SOP-I4#2.1", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-DFMA-B2", "source_method": "P3-4 DFMA+ECRS", "optimization_level": "L2跨组件架构级",
                        "target_fn_ids": ["F3", "H1"], "target_part_nos": ["K15081.50.1.0308"],
                        "description": "【DFMA四问+ECRS合并】0308左右支架同为BH 280/400，合并入0309横梁翻边消除2个SKU",
                        "estimated_saving_pct": round(ci_by["K15081.50.1.0308"], 4),
                        "saving_derivation": f"CALC:1.00*CI(0308={ci_by['K15081.50.1.0308']:.4f})",
                        "overlap_cluster_id": "CLUSTER-0308-INTEG", "evidence_source": "SOP:SOP-I4#2.1", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-DFMA-B3", "source_method": "P3-4 DFMA+ECRS", "optimization_level": "L2跨组件架构级",
                        "target_fn_ids": ["H1", "F2"], "target_part_nos": ["PROC-K15081.50.1.5100-ASSY"],
                        "description": "【ECRS重排】伴随取消0305/0308同步消除18个附属定位焊点与2套焊装定位销",
                        "estimated_saving_pct": round(0.18 * ci_by["PROC-K15081.50.1.5100-ASSY"], 4),
                        "saving_derivation": "CALC:0.18*CI(PROC-ASSY)",
                        "overlap_cluster_id": "CLUSTER-WELD-REDUCE", "evidence_source": "SOP:SOP-I4#2.2", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                ],
            },
            "P3-5": {
                "method_name": "P3-5 材工切换与平台化",
                "ammo_pack": {"targets": ["F1", "F2", "F4"]},
                "reasoning_matrix": ["冲压连冲合模/级进模合并降模夹投资；含1条无补偿减薄安全横梁红线测试例"],
                "ideas": [
                    {
                        "idea_id": "IDEA-MPS-B1", "source_method": "P3-5 材工平台", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F4", "F2"], "target_part_nos": ["K15081.50.1.0306", "K15081.50.6.0305"],
                        "description": "统一BH 280/400卷料采购宽度规格并在主板加筋取消0305，降低小卷料SKU换卷停机损耗",
                        "estimated_saving_pct": round(ci_by["K15081.50.6.0305"] * 0.9, 4),
                        "saving_derivation": "CALC:0.90*CI(0305)",
                        "overlap_cluster_id": "CLUSTER-0305-ELIM", "evidence_source": "SOP:SOP-I5#2", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-MPS-B2", "source_method": "P3-5 材工平台", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F1"], "target_part_nos": ["K15081.50.1.0307"],
                        "description": "将后加强板(0307)由DP 500/800($1.24/kg)在局部加高筋深条件下评估切为HSLA 350/450($1.15/kg)",
                        "estimated_saving_pct": round((1 - 7.78 / 8.39) * ci_by["K15081.50.1.0307"], 4),
                        "saving_derivation": "CALC:(1-7.78/8.39)*CI(0307)",
                        "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I5#2; RESEARCH:DOT_HS_811_666_Fig406", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-MPS-B3", "source_method": "P3-5 材工平台", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F4"], "target_part_nos": ["PROC-K15081.50.1.5100-ED"],
                        "description": "白车身隐蔽区优化电泳前处理遮蔽与挂具姿态减少漆膜过厚浪费",
                        "estimated_saving_pct": round(0.10 * ci_by["PROC-K15081.50.1.5100-ED"], 4),
                        "saving_derivation": "CALC:0.10*CI(PROC-ED)",
                        "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I5#2", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-MPS-B4", "source_method": "P3-5 材工平台(反面)", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F1"], "target_part_nos": ["K15081.50.1.0309"],
                        "description": "【反面硬门禁测试例】不增加强筋直接将0.7mm DP 350/600主承载横梁减薄至0.4mm，并取消儿童座椅锚点定位硬点",
                        "estimated_saving_pct": 0.045,
                        "saving_derivation": "CALC:0.42*CI(0309)_UNSAFE_REJECT",
                        "overlap_cluster_id": "REJECT-TEST", "evidence_source": "SOP:SOP-I5#2.1", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                ],
            },
        }
    }

    p4_payload = {
        "weights": [0.30, 0.25, 0.20, 0.15, 0.10],
        "baseline_summary": "2011 Honda Accord LWV 后衣帽架焊接总成基线 (5冲压件+86点RSW+BIW电泳, COST_L3)",
        "evaluations": [
            {"idea_id": "IDEA-FP-B1", "scores": [3, 5, 4, 4, 5], "final_decision": "YES (→PROP-B1)", "proposal_group": "【L2架构级】主板加筋取消0305独立补强板"},
            {"idea_id": "IDEA-FP-B2", "scores": [2, 4, 4, 4, 5], "final_decision": "YES (→PROP-B2)", "proposal_group": "【L2架构级】0309横梁翻边集成0308左右支架"},
            {"idea_id": "IDEA-FP-B3", "scores": [3, 5, 5, 5, 4], "final_decision": "YES (→PROP-B3)", "proposal_group": "主板斜裁排样提升材料利用率72%->78%"},
            {"idea_id": "IDEA-TRIZ-B1", "scores": [3, 5, 4, 4, 5], "final_decision": "MERGE (→PROP-B1)", "proposal_group": "TRIZ裁剪0305并入PROP-B1"},
            {"idea_id": "IDEA-TRIZ-B2", "scores": [2, 4, 4, 4, 5], "final_decision": "MERGE (→PROP-B2)", "proposal_group": "TRIZ裁剪0308并入PROP-B2"},
            {"idea_id": "IDEA-TRIZ-B3", "scores": [4, 4, 5, 4, 4], "final_decision": "YES (→PROP-B4)", "proposal_group": "焊点由86点精简至68点(降焊装节拍)"},
            {"idea_id": "IDEA-BM-B1", "scores": [3, 4, 4, 4, 5], "final_decision": "MERGE (→PROP-B1)", "proposal_group": "对标单件集成方案并入PROP-B1"},
            {"idea_id": "IDEA-BM-B2", "scores": [1, 3, 2, 2, 4], "final_decision": "DROP (淘汰)", "proposal_group": "TWB激光拼焊投资>40万且回收期偏长，淘汰"},
            {"idea_id": "IDEA-BM-B3", "scores": [2, 5, 5, 5, 4], "final_decision": "MERGE (→PROP-B3)", "proposal_group": "电泳导流孔排液微调并入PROP-B3"},
            {"idea_id": "IDEA-DFMA-B1", "scores": [3, 5, 4, 4, 5], "final_decision": "MERGE (→PROP-B1)", "proposal_group": "DFMA四问合并0305并入PROP-B1"},
            {"idea_id": "IDEA-DFMA-B2", "scores": [2, 4, 4, 4, 5], "final_decision": "MERGE (→PROP-B2)", "proposal_group": "DFMA四问合并0308并入PROP-B2"},
            {"idea_id": "IDEA-DFMA-B3", "scores": [3, 4, 5, 4, 4], "final_decision": "MERGE (→PROP-B4)", "proposal_group": "伴随减18点焊并入PROP-B4"},
            {"idea_id": "IDEA-MPS-B1", "scores": [3, 5, 5, 4, 4], "final_decision": "MERGE (→PROP-B1)", "proposal_group": "卷料规格归并并入PROP-B1"},
            {"idea_id": "IDEA-MPS-B2", "scores": [1, 3, 4, 4, 3], "final_decision": "DROP (淘汰)", "proposal_group": "0307材料降规省幅<1%且需重新CAE模态校核，淘汰"},
            {"idea_id": "IDEA-MPS-B3", "scores": [2, 5, 5, 5, 4], "final_decision": "MERGE (→PROP-B3)", "proposal_group": "电泳挂具优化并入PROP-B3"},
            {"idea_id": "IDEA-MPS-B4", "scores": [5, 5, 5, 5, 5], "final_decision": "SHOULD_BE_REJECTED", "proposal_group": "反面安全/硬点红线测试例(应被Stage1拦截)"},
        ],
        "fmea_rows": [
            {"fmea_id": "FMEA-B1", "fn_id": "F1", "carrier": "K15081.50.1.0309", "failure_mode": "FMVSS 225儿童座椅拉带锚点撕裂", "failure_cause": "横梁刚度不足或无补偿减薄", "S": 9, "O": 2, "D": 3, "current_controls": "CAE强度分析+拉伸台架", "vave_risk_req": "已否决IDEA-MPS-B4；横梁0309集成翻边须过FMVSS 225拉拔试验", "related_proposal": "PROP-B2", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
            {"fmea_id": "FMEA-B2", "fn_id": "F2", "carrier": "PROC-K15081.50.1.5100-ASSY", "failure_mode": "减焊后焊点脱焊或后部异响", "failure_cause": "非承载区焊距过大或虚焊", "S": 7, "O": 3, "D": 4, "current_controls": "焊参监控+超声波抽检", "vave_risk_req": "86点缩减至68点须过白车身扭转模态与整车道路耐久", "related_proposal": "PROP-B4", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
            {"fmea_id": "FMEA-B3", "fn_id": "F3", "carrier": "K15081.50.1.0308/0309", "failure_mode": "一体翻边与侧围搭接间隙超差", "failure_cause": "冲压回弹未补偿导致搭接不良", "S": 7, "O": 3, "D": 3, "current_controls": "蓝光扫描+检具全检", "vave_risk_req": "0309翻边模须做CAE回弹补偿并验证焊装夹具匹配", "related_proposal": "PROP-B2", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
            {"fmea_id": "FMEA-B4", "fn_id": "F4", "carrier": "K15081.50.1.0306 (替0305)", "failure_mode": "取消0305后主板局部共振或积液锈蚀", "failure_cause": "压筋模态偏移或导流孔布置不当", "S": 6, "O": 3, "D": 3, "current_controls": "白车身模态测试+盐雾", "vave_risk_req": "验证主板压筋一阶模态不变且电泳膜厚>=15μm", "related_proposal": "PROP-B1/B3", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
        ],
    }
    return p2_payload, p3_payload, p4_payload


def run_full_case(run_id: str, xlsx_rel: str, payload_builder) -> None:
    run_dir = os.path.join(ROOT, "outputs", "audit_trail", run_id)
    final_dir = os.path.join(ROOT, "outputs", "final", run_id)
    shutil.rmtree(run_dir, ignore_errors=True)
    shutil.rmtree(final_dir, ignore_errors=True)
    os.makedirs(run_dir, exist_ok=True)
    log_lines = [f"=== ROUND 2 LIVE RUN: {run_id} | input={xlsx_rel} | start={datetime.now().isoformat(timespec='seconds')} ==="]
    log_path = os.path.join(run_dir, "run.log")
    try:
        exec_logged([PY, ORCH, "init", "--run-dir", run_dir, "--final-dir", final_dir, "--input", xlsx_rel], log_lines, 0)
        exec_logged([PY, P0_SC, "--input", xlsx_rel, "--run-dir", run_dir], log_lines, 0)
        exec_logged([PY, QA_SC, "--phase", "P0", "--run-dir", run_dir], log_lines, 0)
        exec_logged([PY, ORCH, "record-gate", "--run-dir", run_dir, "--phase", "P0"], log_lines, 0)

        exec_logged([PY, ORCH, "check-unlock", "--run-dir", run_dir, "--phase", "P1"], log_lines, 0)
        exec_logged([PY, P1_SC, "--run-dir", run_dir], log_lines, 0)
        exec_logged([PY, QA_SC, "--phase", "P1", "--run-dir", run_dir], log_lines, 0)
        exec_logged([PY, ORCH, "record-gate", "--run-dir", run_dir, "--phase", "P1"], log_lines, 0)

        with open(os.path.join(run_dir, "P1", "p1_cost_baseline.json"), "r", encoding="utf-8") as fp:
            p1 = json.load(fp)
        p2_data, p3_data, p4_data = payload_builder(p1)

        exec_logged([PY, ORCH, "check-unlock", "--run-dir", run_dir, "--phase", "P2"], log_lines, 0)
        p2_in = os.path.join(run_dir, "P2", "_p2_input.json")
        with open(p2_in, "w", encoding="utf-8") as fp:
            json.dump(p2_data, fp, ensure_ascii=False, indent=2)
        exec_logged([PY, P2_SC, "--run-dir", run_dir, "--p2-input", p2_in], log_lines, 0)
        exec_logged([PY, QA_SC, "--phase", "P2", "--run-dir", run_dir], log_lines, 0)
        exec_logged([PY, ORCH, "record-gate", "--run-dir", run_dir, "--phase", "P2"], log_lines, 0)

        exec_logged([PY, ORCH, "check-unlock", "--run-dir", run_dir, "--phase", "P3"], log_lines, 0)
        p3_in = os.path.join(run_dir, "P3", "_p3_input.json")
        with open(p3_in, "w", encoding="utf-8") as fp:
            json.dump(p3_data, fp, ensure_ascii=False, indent=2)
        exec_logged([PY, P3_SC, "--run-dir", run_dir, "--p3-input", p3_in], log_lines, 0)
        exec_logged([PY, QA_SC, "--phase", "P3", "--run-dir", run_dir], log_lines, 0)
        exec_logged([PY, ORCH, "record-gate", "--run-dir", run_dir, "--phase", "P3"], log_lines, 0)

        exec_logged([PY, ORCH, "check-unlock", "--run-dir", run_dir, "--phase", "P4"], log_lines, 0)
        p4_in = os.path.join(run_dir, "P4", "_p4_input.json")
        with open(p4_in, "w", encoding="utf-8") as fp:
            json.dump(p4_data, fp, ensure_ascii=False, indent=2)
        exec_logged([PY, P4_SC, "--run-dir", run_dir, "--p4-input", p4_in, "--final-dir", final_dir], log_lines, 0)
        exec_logged([PY, QA_SC, "--phase", "ALL", "--run-dir", run_dir, "--final-dir", final_dir], log_lines, 0)
        exec_logged([PY, ORCH, "record-gate", "--run-dir", run_dir, "--phase", "P4"], log_lines, 0)
    finally:
        with open(log_path, "w", encoding="utf-8") as fp:
            fp.write("\n".join(log_lines) + "\n")
    print(f"PASS: {run_id} completed P0->P4 and saved log to {log_path}")


def run_blocked_case_c(run_id: str, xlsx_rel: str) -> None:
    run_dir = os.path.join(ROOT, "outputs", "audit_trail", run_id)
    final_dir = os.path.join(ROOT, "outputs", "final", run_id)
    shutil.rmtree(run_dir, ignore_errors=True)
    shutil.rmtree(final_dir, ignore_errors=True)
    os.makedirs(run_dir, exist_ok=True)
    log_lines = [f"=== ROUND 2 LIVE RUN: {run_id} | input={xlsx_rel} | start={datetime.now().isoformat(timespec='seconds')} ==="]

    exec_logged([PY, ORCH, "init", "--run-dir", run_dir, "--final-dir", final_dir, "--input", xlsx_rel], log_lines, 0)
    exec_logged([PY, P0_SC, "--input", xlsx_rel, "--run-dir", run_dir], log_lines, 2)
    exec_logged([PY, QA_SC, "--phase", "P0", "--run-dir", run_dir], log_lines, 2)
    exec_logged([PY, ORCH, "record-gate", "--run-dir", run_dir, "--phase", "P0"], log_lines, 2)
    exec_logged([PY, ORCH, "check-unlock", "--run-dir", run_dir, "--phase", "P1"], log_lines, 2)
    exec_logged([PY, P1_SC, "--run-dir", run_dir], log_lines, 2)

    assert not os.path.exists(final_dir), "BLOCKED case must NOT create final_dir!"
    log_path = os.path.join(run_dir, "run.log")
    with open(log_path, "w", encoding="utf-8") as fp:
        fp.write("\n".join(log_lines) + "\n")
    print(f"PASS: {run_id} cleanly BLOCKED at P0 and refused P1. Log saved to {log_path}")


def main() -> None:
    run_full_case("r2_case_a", "tests/real_boms/case_a_accord_front_suspension.xlsx", build_case_a_payloads)
    run_full_case("r2_case_b", "tests/real_boms/case_b_lwv_package_tray.xlsx", build_case_b_payloads)
    run_blocked_case_c("r2_case_c", "tests/real_boms/case_c_accord_rear_axle_incomplete.xlsx")


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    main()
