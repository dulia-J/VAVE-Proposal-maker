# -*- coding: utf-8 -*-
"""
VAVE SOP & Skill 升级三类专项实跑验收脚本：
A. 去过拟合异构泛化测试：
   - het_4layer_electrics: 4层 BOM (L1->L2->L3->L4), 整车电气与线束系统 (wire_harness + electronic_assy + BOP)
   - het_ip_magnesium_polymer: 3层混合材质 BOM (钢制/镁压铸 + PP/PC-ABS注塑 + 仪表音频电子), 含 AIAG-VDA AP-H 检验
B. 防污染对抗测试：
   - 对抗 1: 注入历史示例件号(CMP-LATCH-PAWL-01)与示例术语(电动门锁) -> QA-P3-06 拦为 FAIL (RC=2)
   - 对抗 2: 传入跨 run_id 路径或 outputs/final/ 路径 -> CONTAMINATION_BLOCKED 拦截 (RC=2)
   - 对抗 3: P1 PASS 后篡改 p1_cost_baseline.json 模拟未验签草稿 -> check-unlock 与 P2 入口阻断 (RC=2)
C. 完整回归验收：运行 run_smoke_tests.py (含完整 BOM + 缺项阻断 + 红线拦截 + 无输入指引) 并核对全绿。

完整运行日志写至 outputs/audit_trail/vave_upgrade_verify/run.log。
"""

from __future__ import annotations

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
SMOKE_SCRIPT = os.path.join(SKILLS_DIR, "vave-qa-gatekeeper", "scripts", "run_smoke_tests.py")

VERIFY_DIR = os.path.join(ROOT, "outputs", "audit_trail", "vave_upgrade_verify")
INPUTS_DIR = os.path.join(VERIFY_DIR, "inputs")
HET_FINAL_DIR = os.path.join(VERIFY_DIR, "final_het")


def exec_logged(cmd: list[str], log_lines: list[str], expect_rc: int = 0) -> subprocess.CompletedProcess:
    proc = subprocess.run(cmd, cwd=ROOT, capture_output=True, text=True, encoding="utf-8")
    log_lines.append("\n$ " + " ".join(cmd))
    log_lines.append(f"RC={proc.returncode} (expected {expect_rc})")
    if proc.stdout.strip():
        log_lines.append("STDOUT:\n" + proc.stdout.strip())
    if proc.stderr.strip():
        log_lines.append("STDERR:\n" + proc.stderr.strip())
    if proc.returncode != expect_rc:
        raise AssertionError(
            f"Unexpected RC={proc.returncode} (expected {expect_rc}) for {' '.join(cmd)}\n"
            f"STDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
        )
    return proc


def _build_template_workbook(out_xlsx: str, ctx_values: dict, bom_rows: list[list]) -> None:
    wb = openpyxl.load_workbook(os.path.join(ROOT, "RD_输入模版-v4.0.xlsx"))
    ws_bom = wb["RD-BOM输入表"]
    # Clear existing sample rows (row 7 onwards)
    if ws_bom.max_row >= 7:
        ws_bom.delete_rows(7, ws_bom.max_row - 6)
    for r_offset, row_vals in enumerate(bom_rows):
        r_idx = 7 + r_offset
        for c_idx, val in enumerate(row_vals, start=1):
            ws_bom.cell(r_idx, c_idx, val)

    ws_ctx = wb["项目上下文与商业约束卡"]
    for r in range(1, ws_ctx.max_row + 1):
        k = str(ws_ctx.cell(r, 1).value or "").strip()
        for key_prefix, new_val in ctx_values.items():
            if key_prefix in k:
                ws_ctx.cell(r, 2, new_val)
    wb.save(out_xlsx)


def _create_het1_electrics_xlsx(out_xlsx: str) -> None:
    """
    2011 Honda Accord 整车电气与线束系统（NHTSA DOT HS 811 666 App.A p.458 + Sec.5.16 pp.230-231）
    真实 4 层 BOM (L1 -> L2 -> L3 -> L4)，总重 29.751 kg。
    """
    ctx = {
        "目标主研究对象": "2011 Honda Accord 整车电气与线束子系统 (ASSY-ACCORD-ELEC-01)",
        "VAVE研究边界层": "L1_FULL",
        "预估年产量 Q": 200000,
        "剩余生命周期 L": 5,
        "目标单件降本率": 0.12,
        "允许最长静态回收期": 18,
        "强制法规与冻结硬点": "ISO 26262 功能安全 / CISPR 25 EMC 抗扰 / UL94 V-0 阻燃 / 冻结域控接口定义",
        "总成合同/目标总价": None,
    }
    rows = [
        # L1
        [1, "整车电气", "—", "ASSY-ACCORD-ELEC-01", "2011 Honda Accord 电气与线束总成", 1, "总成工序", "", "electronic_assy", None, None, None, None, 0, "", None, "无成本-待估算", "传输整车电力与控制信号并满足EMC与功能安全", "Y", "C-隐蔽不可见", "DOT HS 811 666 App.A p.458 (29.751 kg)", None],
        # L2 Sub 1
        [2, "整车电气", "ASSY-ACCORD-ELEC-01", "SUB-ELEC-PWR-01", "车载供电与蓄电池子系统", 1, "子组件", "", "assembly", None, None, None, None, 0, "", None, "无成本-待估算", "提供整车起动与稳定直流供电", "Y", "B-偶见", "L2供电层", None],
        [3, "整车电气", "SUB-ELEC-PWR-01", "BOP-ACCORD-BAT-01", "12V车用蓄电池总成", 1, "外购BOP", "", "bop_std", 12.444, None, None, None, 0, "无", None, "无成本-待估算", "储存并输出12V起动与稳压电能", "Y", "B-偶见", "App.A p.458 (12.444 kg); Sec.5.16.1 p.230", None],
        # L2 Sub 2
        [2, "整车电气", "ASSY-ACCORD-ELEC-01", "SUB-ELEC-CTRL-01", "车载电控与配电保护子系统", 1, "子组件", "", "electronic_assy", None, None, None, None, 0, "", None, "无成本-待估算", "管理整车域控运算与电路过流熔断保护", "Y", "C-隐蔽不可见", "L2电控层", None],
        [3, "整车电气", "SUB-ELEC-CTRL-01", "BOP-ACCORD-OBC-01", "车载中央控制单元 (OBC)", 1, "外购BOP", "", "bop_std", 2.116, None, None, None, 0, "无", None, "无成本-待估算", "执行车身电气逻辑控制与诊断通讯", "Y", "C-隐蔽不可见", "App.A p.458 (2.116 kg)", None],
        [3, "整车电气", "SUB-ELEC-CTRL-01", "BOP-ACCORD-ECM-01", "发动机控制模块 (ECM)", 1, "外购BOP", "", "bop_std", 0.959, None, None, None, 0, "无", None, "无成本-待估算", "执行动力控制指令采集与输出", "Y", "C-隐蔽不可见", "App.A p.458 (0.959 kg)", None],
        [3, "整车电气", "SUB-ELEC-CTRL-01", "BOP-ACCORD-FUSE-01", "发动机舱继电器与保险丝盒", 1, "外购BOP", "", "bop_std", 0.429, None, None, None, 0, "无", None, "无成本-待估算", "集中配电与过流熔断保护", "Y", "C-隐蔽不可见", "App.A p.458 (0.429 kg)", None],
        # L2 Sub 3 -> 2 L3 intermediate subassemblies -> 5 L4 leaves (4-layer BOM!)
        [2, "整车电气", "ASSY-ACCORD-ELEC-01", "SUB-ELEC-HARN-01", "整车分级线束总成", 1, "子组件", "", "wire_harness", None, None, None, None, 0, "", None, "无成本-待估算", "连接蓄电池、电控单元与全车用电器分支回路", "Y", "C-隐蔽不可见", "L2线束层", None],
        [3, "整车电气", "SUB-ELEC-HARN-01", "SUB-HARN-MAIN-01", "高电流主干线束子组", 1, "子组件", "", "wire_harness", None, None, None, None, 0, "", None, "无成本-待估算", "承载主干大电流回路与仪表核心信号传输", "Y", "C-隐蔽不可见", "L3主干线束中间层", None],
        [4, "整车电气", "SUB-HARN-MAIN-01", "CMP-HARN-INT-01", "车身主地板铜导线束", 1, "自制件", "Cu-Wire", "wire_harness", 4.223, None, 0.18, None, 0, "无", None, "无成本-待估算", "传导车身前后域高电流电力与CAN信号", "Y", "C-隐蔽不可见", "App.A p.458 (4.223 kg)", None],
        [4, "整车电气", "SUB-HARN-MAIN-01", "CMP-HARN-ENG-01", "机舱耐高温三防防护线束", 1, "自制件", "Cu-Wire", "wire_harness", 4.200, None, 0.16, None, 0, "三防漆", None, "无成本-待估算", "传导机舱大电流动力信号并耐受湿热油污", "Y", "C-隐蔽不可见", "App.A p.458 (4.200 kg)", None],
        [4, "整车电气", "SUB-HARN-MAIN-01", "CMP-HARN-IP-01", "仪表板多媒体辅助线束", 1, "自制件", "Cu-Wire", "wire_harness", 3.500, None, 0.14, None, 0, "无", None, "无成本-待估算", "连接显示与影音系统低压供电", "N", "C-隐蔽不可见", "App.A p.458 (3.500 kg)", None],
        [3, "整车电气", "SUB-ELEC-HARN-01", "SUB-HARN-DOOR-01", "车门区域分线束子组", 1, "子组件", "", "wire_harness", None, None, None, None, 0, "", None, "无成本-待估算", "分配左右前后车门分支电源与信号", "N", "C-隐蔽不可见", "L3车门支路中间层", None],
        [4, "整车电气", "SUB-HARN-DOOR-01", "CMP-HARN-FDR-01", "前门分支线束", 2, "自制件", "Cu-Wire", "wire_harness", 0.640, None, 0.05, None, 0, "无", None, "无成本-待估算", "传递前门电气模块低电流驱动与状态信号", "N", "C-隐蔽不可见", "App.A p.458 (2件共1.280 kg)", None],
        [4, "整车电气", "SUB-HARN-DOOR-01", "CMP-HARN-RDR-01", "后门分支线束", 2, "自制件", "Cu-Wire", "wire_harness", 0.300, None, 0.03, None, 0, "无", None, "无成本-待估算", "传递后门执行与开关低电流信号", "N", "C-隐蔽不可见", "App.A p.458 (2件共0.600 kg)", None],
    ]
    _build_template_workbook(out_xlsx, ctx, rows)


def _create_het2_ip_xlsx(out_xlsx: str) -> None:
    """
    2011 Honda Accord 仪表板总成（NHTSA DOT HS 811 666 Sec.5.13.1 pp.214-217 Fig.216）
    跨工艺混合：钢制骨架(可选切镁压铸) + PC-ABS/PP-TD20注塑 + 仪表音频电控模块，总重 31.90 kg。
    """
    ctx = {
        "目标主研究对象": "2011 Honda Accord 仪表板总成 (ASSY-ACCORD-IP-01)",
        "VAVE研究边界层": "L1_FULL",
        "预估年产量 Q": 200000,
        "剩余生命周期 L": 5,
        "目标单件降本率": 0.12,
        "允许最长静态回收期": 18,
        "强制法规与冻结硬点": "FMVSS 201 乘员头碰安全 / 转向柱安装硬点 / A面美学外观底线",
        "总成合同/目标总价": None,
    }
    rows = [
        [1, "仪表板", "—", "ASSY-ACCORD-IP-01", "2011 Honda Accord 仪表板总成", 1, "总成工序", "", "assembly", None, None, None, None, 0, "", None, "无成本-待估算", "承载人机显示、HVAC风道、乘员碰撞保护与转向支撑", "Y", "A-高可见", "DOT HS 811 666 Fig.216 p.216 (31.90 kg)", None],
        [2, "仪表板", "ASSY-ACCORD-IP-01", "SUB-IP-BEAM-01", "仪表板金属骨架横梁子组件", 1, "子组件", "", "welding", None, None, None, None, 0, "", None, "无成本-待估算", "主结构承载转向柱与气囊反力支撑", "Y", "C-隐蔽不可见", "Sec.5.13.1.2 p.215 (11.88 kg)", None],
        [3, "仪表板", "SUB-IP-BEAM-01", "CMP-IP-CCB-01", "钢制管状跨车横梁焊件", 1, "自制件", "Mild 140/270", "stamping", 11.880, 2.0, 0.85, 8, 0, "电泳黑", None, "无成本-待估算", "连接车身A柱与地板并支撑转向管柱与安全气囊", "Y", "C-隐蔽不可见", "Fig.216 p.216 (11.88 kg)", None],
        [2, "仪表板", "ASSY-ACCORD-IP-01", "SUB-IP-PLASTIC-01", "仪表板注塑壳体与风道子组件", 1, "子组件", "", "assembly", None, None, None, None, 0, "", None, "无成本-待估算", "提供A面座舱质感并隐藏包裹风道与内部线束", "Y", "A-高可见", "Fig.216 p.216 (14.10 kg)", None],
        [3, "仪表板", "SUB-IP-PLASTIC-01", "CMP-IP-SHELLA-01", "A面主仪表台面板及吸能盖", 1, "自制件", "PC-ABS", "injection", 3.700, None, 0.75, None, 0, "喷漆", None, "无成本-待估算", "承受FMVSS 201头碰吸能并呈现A面精致外观", "Y", "A-高可见", "Sec.5.13.1.2 p.216 (3.70 kg Class A)", None],
        [3, "仪表板", "SUB-IP-PLASTIC-01", "CMP-IP-SHELLC-01", "非A面隐蔽内部塑料壳体与HVAC风道", 1, "自制件", "PP-TD20", "injection", 10.400, None, 1.40, None, 0, "无", None, "无成本-待估算", "密封导流HVAC气流并定位内部支承件", "N", "C-隐蔽不可见", "Sec.5.13.1.2 p.216 (10.40 kg Non-Class A)", None],
        [2, "仪表板", "ASSY-ACCORD-IP-01", "SUB-IP-ELEC-01", "仪表显示与音频电控子系统", 1, "子组件", "", "electronic_assy", None, None, None, None, 0, "", None, "无成本-待估算", "提供车辆行车状态视觉显示与车载音频交互", "Y", "A-高可见", "Fig.216 p.216 (5.92 kg)", None],
        [3, "仪表板", "SUB-IP-ELEC-01", "BOP-IP-CLUSTER-01", "组合仪表显示模块", 1, "外购BOP", "", "bop_std", 3.140, None, None, None, 0, "无", None, "无成本-待估算", "实时显示车速、故障报警与驾驶状态", "Y", "A-高可见", "Fig.216 p.216 (3.14 kg)", None],
        [3, "仪表板", "SUB-IP-ELEC-01", "BOP-IP-AUDIO-01", "车载音频娱乐主机模块", 1, "外购BOP", "", "bop_std", 2.780, None, None, None, 0, "无", None, "无成本-待估算", "提供多媒体音频与蓝牙交互功能", "N", "A-高可见", "Fig.216 p.216 (2.78 kg)", None],
    ]
    _build_template_workbook(out_xlsx, ctx, rows)


def _het1_payloads(p1: dict) -> tuple[dict, dict, dict]:
    p2 = {
        "p2a": {
            "functions": [
                {
                    "fn_id": "F-L1", "fn_name": "保障 + 整车电气安全供电与信号完整性", "l2_sub": "L1总成",
                    "why_parent": "ISO 26262 功能安全与 CISPR 25 EMC", "interface_flow": "供电至全车域控与用电器",
                    "carrier_part_nos": ["ASSY-ACCORD-ELEC-01"], "safety_reg_flag": "Y",
                    "test1": "Y", "test2": "Y", "test3": "N", "is_high_level": True, "is_harmful": False,
                    "evidence_source": "INPUT:RD-BOM输入表!R7",
                },
                {
                    "fn_id": "F1", "fn_name": "存储并输出 + 12V稳定直流电能", "l2_sub": "SUB-ELEC-PWR-01",
                    "why_parent": "F-L1", "interface_flow": "IF-01输出稳压直流至配电与主干线束",
                    "carrier_part_nos": ["BOP-ACCORD-BAT-01", "PROC-SUB-ELEC-PWR-01"], "safety_reg_flag": "Y",
                    "test1": "Y", "test2": "Y", "test3": "N", "evidence_source": "INPUT:RD-BOM输入表!R8:R9",
                },
                {
                    "fn_id": "F2", "fn_name": "控制并保护 + 域控指令与电路过流熔断", "l2_sub": "SUB-ELEC-CTRL-01",
                    "why_parent": "F-L1", "interface_flow": "IF-02与线束交互控制信号并保护回路",
                    "carrier_part_nos": ["BOP-ACCORD-OBC-01", "BOP-ACCORD-ECM-01", "BOP-ACCORD-FUSE-01", "PROC-SUB-ELEC-CTRL-01", "PROC-ASSY-ACCORD-ELEC-01-ASSY"],
                    "safety_reg_flag": "Y", "test1": "N", "test2": "Y", "test3": "N",
                    "evidence_source": "INPUT:RD-BOM输入表!R10:R13",
                },
                {
                    "fn_id": "F3", "fn_name": "传导 + 主干与分支电流及控制信号", "l2_sub": "SUB-ELEC-HARN-01",
                    "why_parent": "F-L1", "interface_flow": "IF-01/IF-02连接电源、控制单元与门区负载",
                    "carrier_part_nos": ["CMP-HARN-INT-01", "CMP-HARN-ENG-01", "CMP-HARN-IP-01", "CMP-HARN-FDR-01", "CMP-HARN-RDR-01", "PROC-SUB-ELEC-HARN-01", "PROC-SUB-HARN-MAIN-01", "PROC-SUB-HARN-DOOR-01"],
                    "safety_reg_flag": "Y", "test1": "N", "test2": "Y", "test3": "N",
                    "evidence_source": "INPUT:RD-BOM输入表!R14:R21",
                },
                {
                    "fn_id": "F4", "fn_name": "防护 + 机舱线束防湿热耐油污", "l2_sub": "SUB-ELEC-HARN-01",
                    "why_parent": "F3", "interface_flow": "包裹保护机舱大电流线束界面",
                    "carrier_part_nos": ["CMP-HARN-ENG-01"], "safety_reg_flag": "Y",
                    "test1": "N", "test2": "Y", "test3": "Y",
                    "evidence_source": "INPUT:RD-BOM输入表!R17",
                },
                {
                    "fn_id": "H1", "fn_name": "引发 + 铜线束高重量与大线径焦耳压降热损耗", "l2_sub": "SUB-ELEC-HARN-01",
                    "why_parent": "F3", "interface_flow": "伴随IF-01主干导电功耗",
                    "carrier_part_nos": ["CMP-HARN-INT-01", "CMP-HARN-ENG-01"], "safety_reg_flag": "N",
                    "test1": "N", "test2": "N", "test3": "Y", "is_harmful": True,
                    "evidence_source": "RESEARCH:DOT_HS_811_666_Sec5.16.2_p230",
                },
            ],
            "interfaces": [
                {"id": "IF-01", "flow": "SUB-PWR(F1) -> SUB-HARN(F3)", "type": "大电流直流供电流", "risk": "H1压降损耗与铜重过剩"},
                {"id": "IF-02", "flow": "SUB-CTRL(F2) <-> SUB-HARN(F3)", "type": "控制信号与EMC屏蔽流", "risk": "端子压接氧化与信号串扰"},
            ],
        },
        "p2b": {
            "arbitration_logs": [
                {"pair": "F2 vs F4", "round1_values": [3, 3, 4, 2, 1], "range": 3, "resolution": "R3质法澄清机舱防护UL94与湿热阻燃底线后收敛为 F2/F4 极差<=2"},
            ],
            "experts": [
                {"role": "R1-研发(RD)", "criteria": "SOP-E4#2.1 架构不可替代性", "upper_triangle": [[0, 3, 3, 3], [0, 0, 3, 3], [0, 0, 0, 3], [0, 0, 0, 0]]},
                {"role": "R2-工艺(ME/IE)", "criteria": "SOP-E4#2.1 压接/SMT装联关键度", "upper_triangle": [[0, 2, 3, 3], [0, 0, 3, 3], [0, 0, 0, 2], [0, 0, 0, 0]]},
                {"role": "R3-质法(QE/Reg)", "criteria": "SOP-E4#2.1 ISO26262/UL94安全等级", "upper_triangle": [[0, 2, 3, 3], [0, 0, 3, 3], [0, 0, 0, 2], [0, 0, 0, 0]]},
                {"role": "R4-成本(CE)", "criteria": "SOP-E4#2.1 铜导线与电子件资源替代率", "upper_triangle": [[0, 3, 2, 3], [0, 0, 1, 3], [0, 0, 0, 3], [0, 0, 0, 0]]},
                {"role": "R5-市场(Sales)", "criteria": "SOP-E4#2.1 故障保修感知底线", "upper_triangle": [[0, 3, 3, 3], [0, 0, 3, 3], [0, 0, 0, 2], [0, 0, 0, 0]]},
            ],
        },
        "p2c": {
            "allocations": [
                {"part_no": "BOP-ACCORD-BAT-01", "rule": "RULE-1", "weights": {"F1": 1.0}, "basis": "12V蓄电池仅服务F1供电储能"},
                {"part_no": "BOP-ACCORD-OBC-01", "rule": "RULE-1", "weights": {"F2": 1.0}, "basis": "OBC仅服务F2整车域控制"},
                {"part_no": "BOP-ACCORD-ECM-01", "rule": "RULE-1", "weights": {"F2": 1.0}, "basis": "ECM仅服务F2动力电控"},
                {"part_no": "BOP-ACCORD-FUSE-01", "rule": "RULE-1", "weights": {"F2": 1.0}, "basis": "保险丝盒仅服务F2过流熔断保护"},
                {"part_no": "CMP-HARN-INT-01", "rule": "RULE-1", "weights": {"F3": 1.0}, "basis": "车身主干线束仅服务F3导电与信号传输"},
                {"part_no": "CMP-HARN-ENG-01", "rule": "RULE-2", "surface_fn": "F4", "base_weights": {"F3": 1.0}, "basis": "F4=三防漆处理费/总指；基体100%服务F3传导"},
                {"part_no": "CMP-HARN-IP-01", "rule": "RULE-1", "weights": {"F3": 1.0}, "basis": "仪表板辅助线束服务F3低压传导"},
                {"part_no": "CMP-HARN-FDR-01", "rule": "RULE-1", "weights": {"F3": 1.0}, "basis": "前门分线束服务F3支路传导"},
                {"part_no": "CMP-HARN-RDR-01", "rule": "RULE-1", "weights": {"F3": 1.0}, "basis": "后门分线束服务F3支路传导"},
                {"part_no": "PROC-SUB-ELEC-PWR-01", "rule": "RULE-4", "weights": {"F1": 1.0}, "basis": "供电总成装配工序归F1"},
                {"part_no": "PROC-SUB-ELEC-CTRL-01", "rule": "RULE-4", "weights": {"F2": 1.0}, "basis": "电控单元装配工序归F2"},
                {"part_no": "PROC-SUB-ELEC-HARN-01", "rule": "RULE-4", "weights": {"F3": 1.0}, "basis": "线束L2总成捆扎工序归F3"},
                {"part_no": "PROC-SUB-HARN-MAIN-01", "rule": "RULE-4", "weights": {"F3": 0.9, "F4": 0.1}, "basis": "主干线束装测90%归F3+10%防护涂覆检验归F4"},
                {"part_no": "PROC-SUB-HARN-DOOR-01", "rule": "RULE-4", "weights": {"F3": 1.0}, "basis": "车门分线束装测归F3"},
                {"part_no": "PROC-ASSY-ACCORD-ELEC-01-ASSY", "rule": "RULE-4", "weights": {"F1": 0.2, "F2": 0.4, "F3": 0.4}, "basis": "总成EOL通电与CAN通讯全检工步占比"},
            ]
        },
        "p2d": {
            "routing": [
                {"fn_id": "F1", "fn_name": "存储并输出 + 12V稳定直流电能", "node_class": "① 主基本功能", "why_parent": "FH", "p3_route": "P3-3 蓄电池轻量化规格对标(12.4->11.3kg)", "fmea_s_chain": "F1失效 -> 整车失电瘫痪 -> S=8"},
                {"fn_id": "F2", "fn_name": "控制并保护 + 域控与回路过流", "node_class": "② 核心电控功能", "why_parent": "FH", "p3_route": "P3-5/P3-1 域控接口与配电优化(受ISO26262保护)", "fmea_s_chain": "F2失效 -> 违背ISO 26262功能安全 -> S=9"},
                {"fn_id": "F3", "fn_name": "传导 + 主干与分支电流及信号", "node_class": "③ 低VI主攻(线束铜重过高)", "why_parent": "FH", "p3_route": "P3-1/P3-2/P3-4/P3-5 铜转铝线束 + 分支压接统型", "fmea_s_chain": "F3失效 -> 熔断短路或失灵 -> S=8"},
                {"fn_id": "F4", "fn_name": "防护 + 机舱线束防湿热耐油污", "node_class": "④ 伴随防护衍生", "why_parent": "F3", "p3_route": "P3-2/P3-5 局部热防护护套替代整束重涂覆", "fmea_s_chain": "F4失效 -> 绝缘破损引发起火 -> S=9"},
                {"fn_id": "H1", "fn_name": "引发 + 铜线束高重量与大线径散热损耗", "node_class": "⑤ 有害副作用", "why_parent": "F3", "p3_route": "P3-2 TRIZ空间分离与铝导体替代", "fmea_s_chain": "温升过载退化 -> S=7"},
            ]
        },
    }

    p3 = {
        "pages": {
            "P3-1": {
                "method_name": "P3-1 第一性原理",
                "ammo_pack": {"targets": ["F3", "F1"]},
                "reasoning_matrix": ["欧姆电阻方程 R=rho*L/S: 等电导条件下铝密度(2.7g/cm3)仅为铜(8.9g/cm3)的30%", "优化布线最短路径降低主干线束长度"],
                "ideas": [
                    {"idea_id": "IDEA-FP-E1", "source_method": "P3-1 第一性原理", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F3", "H1"], "target_part_nos": ["CMP-HARN-INT-01", "CMP-HARN-ENG-01"], "description": "依据等电导第一性原理，将3-160mm2中高电流铜主干线束按Al-Wire铝导体(1.6倍等效截面积)切换，降重20%并大幅压低导体成本(DOT HS 811 666 Sec.5.16.2)", "estimated_saving_pct": 0.0860, "saving_derivation": "CALC:0.18*(CI(CMP-HARN-INT-01)+CI(CMP-HARN-ENG-01))", "overlap_cluster_id": "CLUSTER-AL-HARNESS", "evidence_source": "RESEARCH:DOT_HS_811_666_Sec5.16.2_p230", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                    {"idea_id": "IDEA-FP-E2", "source_method": "P3-1 第一性原理", "optimization_level": "L2跨组件架构级", "target_fn_ids": ["F3"], "target_part_nos": ["SUB-HARN-DOOR-01", "CMP-HARN-FDR-01", "CMP-HARN-RDR-01"], "description": "优化前后门分支线束过门拓扑路径并并入主干分支预制模块，缩短单车门线束长度", "estimated_saving_pct": 0.0128, "saving_derivation": "CALC:0.12*(CI(CMP-HARN-FDR-01)+CI(CMP-HARN-RDR-01))", "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I1#2", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                    {"idea_id": "IDEA-FP-E3", "source_method": "P3-1 第一性原理", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F1"], "target_part_nos": ["BOP-ACCORD-BAT-01"], "action_type": "process_efficiency", "description": "在不降低CCA冷起动容量指标的前提下，优化铅酸蓄电池极板叠片效率与槽盖统一壳模轻量化(12.4kg降至11.3kg平台标准品)", "estimated_saving_pct": 0.0070, "saving_derivation": "CALC:0.09*CI(BOP-ACCORD-BAT-01)", "overlap_cluster_id": "CLUSTER-BAT-RIGHTSIZE", "evidence_source": "RESEARCH:DOT_HS_811_666_Sec5.16.1_p230", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                ],
            },
            "P3-2": {
                "method_name": "P3-2 TRIZ矛盾与裁剪",
                "ammo_pack": {"targets": ["H1", "F3", "F4"]},
                "reasoning_matrix": ["TRIZ 空间分离与#3局部质量解决铜转铝端子电偶腐蚀矛盾", "选区强化三防漆涂覆提高工艺效率"],
                "ideas": [
                    {"idea_id": "IDEA-TRIZ-E1", "source_method": "P3-2 TRIZ", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F3", "H1"], "target_part_nos": ["CMP-HARN-INT-01", "CMP-HARN-ENG-01"], "description": "应用#3局部质量与#24中介物：铝导线主干仅在端部采用密封超声焊/双金属防腐压接套管防止电偶腐蚀", "estimated_saving_pct": 0.0717, "saving_derivation": "CALC:0.15*(CI(CMP-HARN-INT-01)+CI(CMP-HARN-ENG-01))", "overlap_cluster_id": "CLUSTER-AL-HARNESS", "evidence_source": "SOP:SOP-I2#2.3; RESEARCH:DOT_HS_811_666_Sec5.16.2", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                    {"idea_id": "IDEA-TRIZ-E2", "source_method": "P3-2 TRIZ", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F4"], "target_part_nos": ["CMP-HARN-ENG-01"], "action_type": "process_efficiency", "description": "空间分离：机舱线束高热/近液关键区维持三防强化涂层，干冷过渡段采用高效自动化阻燃波纹管包覆提效", "estimated_saving_pct": 0.0007, "saving_derivation": "CALC:0.40*FINISH_CI(CMP-HARN-ENG-01)", "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I2#2.2", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                    {"idea_id": "IDEA-TRIZ-E3", "source_method": "P3-2 TRIZ", "optimization_level": "L2跨组件架构级", "target_fn_ids": ["F2", "F3"], "target_part_nos": ["BOP-ACCORD-FUSE-01", "CMP-HARN-IP-01"], "description": "应用裁剪法则B：将分散门区辅助熔断功能集成进中央配电盒预留通道，精简辅助供电支路", "estimated_saving_pct": 0.0119, "saving_derivation": "CALC:0.06*CI(CMP-HARN-IP-01)", "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I2#2.1", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                ],
            },
            "P3-3": {
                "method_name": "P3-3 竞品拆解对标",
                "has_physical_teardown_report": False,
                "ammo_pack": {"targets": ["F1", "F3", "F2"]},
                "reasoning_matrix": ["无实件拆解报告，依据 NHTSA Sec.5.16 公开对标路线并强制挂 YS_NO_TEARDOWN_TRUTH"],
                "ideas": [
                    {"idea_id": "IDEA-BM-E1", "source_method": "P3-3 竞品对标", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F1"], "target_part_nos": ["BOP-ACCORD-BAT-01"], "action_type": "process_efficiency", "description": "同平台轻量化对标(Civic 11.3kg高能量密度极板铅酸蓄电池)，在保持同等起动性能前提下节省1.1kg且降低BOP采购价", "estimated_saving_pct": 0.0070, "saving_derivation": "CALC:0.09*CI(BOP-ACCORD-BAT-01)", "overlap_cluster_id": "CLUSTER-BAT-RIGHTSIZE", "evidence_source": "RESEARCH:DOT_HS_811_666_Sec5.16.1_p230", "yellow_signs": ["YS_NO_TEARDOWN_TRUTH"]},
                    {"idea_id": "IDEA-BM-E2", "source_method": "P3-3 竞品对标", "optimization_level": "L1系统架构级", "target_fn_ids": ["F3"], "target_part_nos": ["CMP-HARN-IP-01", "SUB-ELEC-HARN-01"], "description": "评估行业多路复用总线(Multiplexing)替代仪表多芯硬线(注：现阶段工艺成熟度与成本尚高，留作P4比选)", "estimated_saving_pct": 0.0198, "saving_derivation": "CALC:0.10*CI(CMP-HARN-IP-01)", "overlap_cluster_id": "STANDALONE", "evidence_source": "RESEARCH:DOT_HS_811_666_Sec5.16.2_p230", "yellow_signs": ["YS_NO_TEARDOWN_TRUTH"]},
                    {"idea_id": "IDEA-BM-E3", "source_method": "P3-3 竞品对标", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F2", "F3"], "target_part_nos": ["CMP-HARN-FDR-01", "CMP-HARN-RDR-01"], "description": "对标行业自动化全自动下线压接端子线束，降低门线束手工压接人工工时", "estimated_saving_pct": 0.0106, "saving_derivation": "CALC:0.10*(CI(CMP-HARN-FDR-01)+CI(CMP-HARN-RDR-01))", "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I3#2.1", "yellow_signs": ["YS_NO_TEARDOWN_TRUTH"]},
                ],
            },
            "P3-4": {
                "method_name": "P3-4 DFMA与ECRS",
                "ammo_pack": {"targets": ["F3", "F2"]},
                "reasoning_matrix": ["ECRS合并EOL通断与CAN总线测试台架", "标准化前后门分支接插件实现防呆极简装配"],
                "ideas": [
                    {"idea_id": "IDEA-DFMA-E1", "source_method": "P3-4 DFMA+ECRS", "optimization_level": "L2跨组件架构级", "target_fn_ids": ["F2", "F3"], "target_part_nos": ["PROC-ASSY-ACCORD-ELEC-01-ASSY"], "description": "【ECRS-合并】将蓄电池/配电盒静态导通与线束EOL测试台架合并为单次并测工位，保持100%测试覆盖下降节拍20%", "estimated_saving_pct": 0.0004, "saving_derivation": "CALC:0.20*CI(PROC-ASSY-ACCORD-ELEC-01-ASSY)", "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I4#2.2", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                    {"idea_id": "IDEA-DFMA-E2", "source_method": "P3-4 DFMA+ECRS", "optimization_level": "L2跨组件架构级", "target_fn_ids": ["F3"], "target_part_nos": ["SUB-HARN-DOOR-01", "CMP-HARN-FDR-01", "CMP-HARN-RDR-01"], "description": "【ECRS-简化】统一左右前后门分线束盲插防错色标与接插力规范，降低总装防错工时", "estimated_saving_pct": 0.0086, "saving_derivation": "CALC:0.08*CI(SUB-HARN-DOOR-01)", "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I4#2.2", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                    {"idea_id": "IDEA-DFMA-E3", "source_method": "P3-4 DFMA+ECRS", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F3"], "target_part_nos": ["CMP-HARN-IP-01"], "description": "【ECRS-简化】将仪表辅助线束过盈包覆胶带由连续全缠改为非热非摩擦区间隔捆扎，降工时与辅材消耗", "estimated_saving_pct": 0.0059, "saving_derivation": "CALC:0.03*CI(CMP-HARN-IP-01)", "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I4#2.2", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                ],
            },
            "P3-5": {
                "method_name": "P3-5 材工切换与平台化",
                "ammo_pack": {"targets": ["F3", "F1", "F4"]},
                "reasoning_matrix": ["Al-Wire 导体(24元/kg)替代Cu-Wire(68元/kg)", "车规门线束接插件平台共件统采"],
                "ideas": [
                    {"idea_id": "IDEA-MPS-E1", "source_method": "P3-5 材工平台", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F3", "H1"], "target_part_nos": ["CMP-HARN-INT-01", "CMP-HARN-IP-01"], "description": "【材料切换】主干中大型回路切换车规Al-Wire铝导线，按等电导截面积补偿并通过温升与防电偶腐蚀验证", "estimated_saving_pct": 0.0699, "saving_derivation": "CALC:0.16*(CI(CMP-HARN-INT-01)+CI(CMP-HARN-IP-01))", "overlap_cluster_id": "CLUSTER-AL-HARNESS", "evidence_source": "SOP:SOP-I5#2", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                    {"idea_id": "IDEA-MPS-E2", "source_method": "P3-5 材工平台", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F3"], "target_part_nos": ["CMP-HARN-FDR-01", "CMP-HARN-RDR-01"], "description": "【BOP平台共件】前后门支路线束端子与护套统采跨车系标准件，减少SKU 40%", "estimated_saving_pct": 0.0138, "saving_derivation": "CALC:0.13*(CI(CMP-HARN-FDR-01)+CI(CMP-HARN-RDR-01))", "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I5#2.2", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                    {"idea_id": "IDEA-MPS-E3", "source_method": "P3-5 材工平台", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F1"], "target_part_nos": ["BOP-ACCORD-BAT-01"], "description": "评估切换锂离子电池(12.4kg->4.6kg, Sec.5.16.1 p.230)，虽减重明显但BOM单价大幅飙升数百美元，经济性不成立", "estimated_saving_pct": -0.3497, "saving_derivation": "CALC:COST_DELTA(180,994,2327.87) (锂电溢价致成本反升)", "overlap_cluster_id": "DROP-ECON", "evidence_source": "RESEARCH:DOT_HS_811_666_Sec5.16.1_p230", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                ],
            },
        }
    }

    p4 = {
        "weights": [0.30, 0.25, 0.20, 0.15, 0.10],
        "baseline_summary": "2011 Honda Accord 电气与线束基线 (29.751 kg: 铜导体主干/分支线束 + 铅酸12.4kg + OBC/ECM/Fuse)",
        "evaluations": [
            {"idea_id": "IDEA-FP-E1", "scores": [5, 4, 4, 4, 4], "final_decision": "YES (→PROP-E1)", "proposal_group": "铜转铝主干线束降重降本主方案"},
            {"idea_id": "IDEA-FP-E2", "scores": [2, 5, 5, 4, 5], "final_decision": "MERGE (→PROP-E2)", "proposal_group": "门线束拓扑缩短并入支路平台包"},
            {"idea_id": "IDEA-FP-E3", "scores": [3, 5, 5, 5, 4], "final_decision": "MERGE (→PROP-E3)", "proposal_group": "蓄电池容量精准化并入PROP-E3"},
            {"idea_id": "IDEA-TRIZ-E1", "scores": [4, 4, 4, 4, 4], "final_decision": "MERGE (→PROP-E1)", "proposal_group": "双金属压接防电偶腐蚀工艺并入PROP-E1"},
            {"idea_id": "IDEA-TRIZ-E2", "scores": [2, 4, 5, 4, 4], "final_decision": "MERGE (→PROP-E1)", "proposal_group": "机舱选区三防防护并入PROP-E1"},
            {"idea_id": "IDEA-TRIZ-E3", "scores": [2, 3, 3, 3, 4], "final_decision": "DROP (淘汰)", "proposal_group": "改动中央配电盒需重新验证ISO 26262安全周期长"},
            {"idea_id": "IDEA-BM-E1", "scores": [3, 5, 5, 5, 4], "final_decision": "YES (→PROP-E3)", "proposal_group": "Civic 11.3kg蓄电池跨平台直采降重1.1kg"},
            {"idea_id": "IDEA-BM-E2", "scores": [3, 3, 2, 2, 4], "final_decision": "DROP (淘汰)", "proposal_group": "多路复用总线当前产业化成本偏高暂不切换"},
            {"idea_id": "IDEA-BM-E3", "scores": [2, 4, 4, 4, 5], "final_decision": "MERGE (→PROP-E2)", "proposal_group": "自动压接并入门线束优化包"},
            {"idea_id": "IDEA-DFMA-E1", "scores": [2, 5, 4, 4, 5], "final_decision": "YES (→PROP-E4)", "proposal_group": "EOL测试并发合并缩短节拍"},
            {"idea_id": "IDEA-DFMA-E2", "scores": [2, 5, 5, 5, 5], "final_decision": "MERGE (→PROP-E2)", "proposal_group": "门线束防错色标并入PROP-E2"},
            {"idea_id": "IDEA-DFMA-E3", "scores": [1, 5, 5, 5, 4], "final_decision": "MERGE (→PROP-E2)", "proposal_group": "C区多余织物标识消减并入PROP-E2"},
            {"idea_id": "IDEA-MPS-E1", "scores": [5, 4, 4, 4, 4], "final_decision": "YES (→PROP-E1)", "proposal_group": "Al-Wire主干材料切换核心降本"},
            {"idea_id": "IDEA-MPS-E2", "scores": [3, 5, 5, 5, 5], "final_decision": "YES (→PROP-E2)", "proposal_group": "车门支路端子与护套跨平台共件统采"},
            {"idea_id": "IDEA-MPS-E3", "scores": [1, 3, 1, 2, 3], "final_decision": "DROP (淘汰)", "proposal_group": "锂电池单价高出数百美元商业不可行"},
        ],
        "fmea_rows": [
            {"fmea_id": "FMEA-E1", "fn_id": "F3/H1", "carrier": "CMP-HARN-INT-01 / ENG-01", "linked_idea_ids": ["IDEA-FP-E1", "IDEA-TRIZ-E1", "IDEA-MPS-E1"], "failure_mode": "铝导体端接处电偶腐蚀或压接温升超标", "failure_cause": "异种金属潮湿电解腐蚀或压接变形不足", "S": 8, "O": 3, "D": 4, "current_controls": "压接剖面金相与导通电阻抽检", "vave_risk_req": "采用密封超声焊/双金属防腐套管并通过双85盐雾温升DV", "related_proposal": "PROP-E1", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
            {"fmea_id": "FMEA-E2", "fn_id": "F1", "carrier": "BOP-ACCORD-BAT-01", "linked_idea_ids": ["IDEA-FP-E3", "IDEA-BM-E1"], "failure_mode": "低温冷起动电压跌落不足", "failure_cause": "蓄电池轻量化壳模优化后低温电解液活性波动", "S": 8, "O": 2, "D": 3, "current_controls": "冷起动CCA台架检验", "vave_risk_req": "须通过-30℃低温冷起动整车循环与静置保电验证", "related_proposal": "PROP-E3", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
            {"fmea_id": "FMEA-E3", "fn_id": "F3", "carrier": "CMP-HARN-FDR-01 / RDR-01", "linked_idea_ids": ["IDEA-FP-E2", "IDEA-BM-E3", "IDEA-DFMA-E2", "IDEA-DFMA-E3", "IDEA-MPS-E2"], "failure_mode": "车门高频弯折断线或接插件退针", "failure_cause": "门线束支路重排或共件端子锁定力偏差", "S": 8, "O": 2, "D": 3, "current_controls": "EOL导通与端子拉拔力全检", "vave_risk_req": "门线束须过10万次车门开合动态弯折及CISPR 25 EMC校验", "related_proposal": "PROP-E2", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
            {"fmea_id": "FMEA-E4", "fn_id": "F4", "carrier": "CMP-HARN-ENG-01", "linked_idea_ids": ["IDEA-TRIZ-E2"], "failure_mode": "机舱线束过渡段防护切换后湿热老化绝缘退化", "failure_cause": "波纹管防磨边界定位偏差", "S": 9, "O": 2, "D": 3, "current_controls": "双85湿热耐久与高低温油污耐受抽检", "vave_risk_req": "高热/近液区维持全三防涂覆，过渡段须过UL94与耐油污验证", "related_proposal": "PROP-E1", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
            {"fmea_id": "FMEA-E5", "fn_id": "F2/F3", "carrier": "PROC-ASSY-ACCORD-ELEC-01-ASSY", "linked_idea_ids": ["IDEA-DFMA-E1"], "failure_mode": "EOL并发测试台架串扰漏检过流或CAN异常", "failure_cause": "并发测试电源激励隔离时间不足", "S": 9, "O": 2, "D": 3, "current_controls": "已知故障样件防错每日点检", "vave_risk_req": "并测EOL须通过ISO 26262台架隔离与标准故障样件100%拦截校验", "related_proposal": "PROP-E4", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
        ],
    }
    return p2, p3, p4


def _het2_ip_payloads(p1: dict) -> tuple[dict, dict, dict]:
    p2 = {
        "p2a": {
            "functions": [
                {"fn_id": "F-L1", "fn_name": "保障 + 乘员碰撞安全、人机显示与座舱风道功能", "l2_sub": "L1总成", "why_parent": "FMVSS 201 法规与人机工学", "interface_flow": "连接车身A柱/转向柱/HVAC主机", "carrier_part_nos": ["ASSY-ACCORD-IP-01"], "safety_reg_flag": "Y", "test1": "Y", "test2": "Y", "test3": "N", "is_high_level": True, "is_harmful": False, "evidence_source": "INPUT:RD-BOM输入表!R7"},
                {"fn_id": "F1", "fn_name": "支撑并约束 + 转向管柱与正面碰撞结构载荷", "l2_sub": "SUB-IP-BEAM-01", "why_parent": "F-L1", "interface_flow": "IF-01承接A柱与转向管柱冻结硬点", "carrier_part_nos": ["CMP-IP-CCB-01", "PROC-SUB-IP-BEAM-01", "PROC-ASSY-ACCORD-IP-01-ASSY"], "safety_reg_flag": "Y", "test1": "Y", "test2": "Y", "test3": "N", "evidence_source": "INPUT:RD-BOM输入表!R8:R9"},
                {"fn_id": "F2", "fn_name": "吸能并覆盖 + A面乘员头碰安全与内外壳体防护", "l2_sub": "SUB-IP-PLASTIC-01", "why_parent": "F-L1", "interface_flow": "IF-02包裹骨架并引导HVAC风道气流", "carrier_part_nos": ["CMP-IP-SHELLA-01", "CMP-IP-SHELLC-01", "PROC-SUB-IP-PLASTIC-01"], "safety_reg_flag": "Y", "test1": "N", "test2": "Y", "test3": "N", "evidence_source": "INPUT:RD-BOM输入表!R10:R12"},
                {"fn_id": "F3", "fn_name": "交互 + 行车信息显示与车载音频输出", "l2_sub": "SUB-IP-ELEC-01", "why_parent": "F-L1", "interface_flow": "IF-03接入IP主线束与CAN信号", "carrier_part_nos": ["BOP-IP-CLUSTER-01", "BOP-IP-AUDIO-01", "PROC-SUB-IP-ELEC-01"], "safety_reg_flag": "Y", "test1": "N", "test2": "Y", "test3": "N", "evidence_source": "INPUT:RD-BOM输入表!R13:R15"},
                {"fn_id": "H1", "fn_name": "引发 + 钢制横梁分体焊接公差累积与重量过剩", "l2_sub": "SUB-IP-BEAM-01", "why_parent": "F1", "interface_flow": "伴随IF-01连接转向与A柱界面", "carrier_part_nos": ["CMP-IP-CCB-01"], "safety_reg_flag": "N", "test1": "N", "test2": "N", "test3": "Y", "is_harmful": True, "evidence_source": "RESEARCH:DOT_HS_811_666_Sec5.13.1.2_p215"},
            ],
            "interfaces": [
                {"id": "IF-01", "flow": "SUB-IP-BEAM(F1) <-> 车身A柱/转向管柱", "type": "结构载荷与几何基准流", "risk": "H1焊接公差与刚度重量矛盾"},
                {"id": "IF-02", "flow": "SUB-IP-PLASTIC(F2) <-> SUB-IP-BEAM(F1)", "type": "表面覆盖与头碰吸能流", "risk": "A面喷涂/表皮与C面壁厚冗余"},
            ],
        },
        "p2b": {
            "arbitration_logs": [{"pair": "F1 vs F2", "round1_values": [3, 2, 4, 2, 1], "range": 3, "resolution": "R3/R5对齐FMVSS 201吸能与结构主载界限后收敛为极差<=2"}],
            "experts": [
                {"role": "R1-研发(RD)", "criteria": "SOP-E4#2.1 碰撞与模态不可替代性", "upper_triangle": [[0, 3, 3], [0, 0, 3], [0, 0, 0]]},
                {"role": "R2-工艺(ME/IE)", "criteria": "SOP-E4#2.1 焊装/压铸/注塑CPK关键度", "upper_triangle": [[0, 2, 3], [0, 0, 3], [0, 0, 0]]},
                {"role": "R3-质法(QE/Reg)", "criteria": "SOP-E4#2.1 FMVSS 201 法规严重度", "upper_triangle": [[0, 3, 3], [0, 0, 3], [0, 0, 0]]},
                {"role": "R4-成本(CE)", "criteria": "SOP-E4#2.1 多工艺成本替代弹性", "upper_triangle": [[0, 2, 2], [0, 0, 2], [0, 0, 0]]},
                {"role": "R5-市场(Sales)", "criteria": "SOP-E4#2.1 A面美学感知度", "upper_triangle": [[0, 2, 2], [0, 0, 2], [0, 0, 0]]},
            ],
        },
        "p2c": {
            "allocations": [
                {"part_no": "CMP-IP-CCB-01", "rule": "RULE-2", "surface_fn": "F1", "base_weights": {"F1": 1.0}, "basis": "F1=电泳黑费/总指；基体100%服务F1结构支撑"},
                {"part_no": "CMP-IP-SHELLA-01", "rule": "RULE-2", "surface_fn": "F2", "base_weights": {"F2": 1.0}, "basis": "F2=喷漆A面处理费/总指；基体100%归F2碰撞吸能"},
                {"part_no": "CMP-IP-SHELLC-01", "rule": "RULE-3", "weights": {"F2": 0.85, "F1": 0.15}, "basis": "隐蔽风道与壳体85%服务F2包裹+15%辅助定位"},
                {"part_no": "BOP-IP-CLUSTER-01", "rule": "RULE-1", "weights": {"F3": 1.0}, "basis": "组合仪表100%服务F3行车视觉交互"},
                {"part_no": "BOP-IP-AUDIO-01", "rule": "RULE-1", "weights": {"F3": 1.0}, "basis": "音频主机100%服务F3音频输出"},
                {"part_no": "PROC-SUB-IP-BEAM-01", "rule": "RULE-4", "weights": {"F1": 1.0}, "basis": "横梁子组件装焊工序归F1"},
                {"part_no": "PROC-SUB-IP-PLASTIC-01", "rule": "RULE-4", "weights": {"F2": 1.0}, "basis": "塑料子总成装配工序归F2"},
                {"part_no": "PROC-SUB-IP-ELEC-01", "rule": "RULE-4", "weights": {"F3": 1.0}, "basis": "电子子系统装测工序归F3"},
                {"part_no": "PROC-ASSY-ACCORD-IP-01-ASSY", "rule": "RULE-4", "weights": {"F1": 0.3, "F2": 0.4, "F3": 0.3}, "basis": "总成合装EOL检具工步占比"},
            ]
        },
        "p2d": {
            "routing": [
                {"fn_id": "F1", "fn_name": "支撑并约束 + 转向管柱与碰撞载荷", "node_class": "① 主基本功能(安全)", "why_parent": "FH", "p3_route": "P3-1/P3-2 镁压铸一体化裁剪支架焊缝", "fmea_s_chain": "F1失效 -> 转向柱碰撞位移超标(FMVSS) -> S=9"},
                {"fn_id": "F2", "fn_name": "吸能并覆盖 + A面头碰与隐蔽风道", "node_class": "② 核心结构与界面", "why_parent": "FH", "p3_route": "P3-5/P3-1 非A面PP-TD20切换MuCell微发泡减重25%", "fmea_s_chain": "F2失效 -> 违背FMVSS 201头碰法规 -> S=9"},
                {"fn_id": "F3", "fn_name": "交互 + 行车信息显示与音频输出", "node_class": "③ 电控交互模块", "why_parent": "FH", "p3_route": "P3-3/P3-4 仪表与音频外壳MuCell轻量化+EOL并台", "fmea_s_chain": "F3失效 -> 车速/报警丢失 -> S=7"},
                {"fn_id": "H1", "fn_name": "引发 + 钢制横梁分体焊接公差累积与重量过剩", "node_class": "④ 有害副作用", "why_parent": "F1", "p3_route": "P3-2 TRIZ一体压铸合并", "fmea_s_chain": "硬点公差超差异响 -> S=7"},
            ]
        },
    }

    p3 = {
        "pages": {
            "P3-1": {
                "method_name": "P3-1 第一性原理",
                "ammo_pack": {"targets": ["F1", "F2", "H1"]},
                "reasoning_matrix": ["比刚度方程与整体模流成型去除分体钢支架焊装", "非A面注塑件利用MuCell物理微发泡孔隙在不降比刚度下减重25%"],
                "ideas": [
                    {"idea_id": "IDEA-FP-I1", "source_method": "P3-1 第一性原理", "optimization_level": "L2跨组件架构级", "target_fn_ids": ["F1", "H1"], "target_part_nos": ["CMP-IP-CCB-01"], "description": "采用Mg-AM60B一体压铸镁合金横梁替代多支架钢焊管梁(11.88kg->6.50kg, 减重45%, Sec.5.13.1.2)，一次性合并附属安装耳与提升尺寸精度(成本净增+$15.43由P4客观淘汰)", "estimated_saving_pct": -0.0401, "saving_derivation": "CALC:-15.43/385.0 (镁横梁单车成本净增+$15.43，留待P4客观淘汰)", "overlap_cluster_id": "CLUSTER-MG-BEAM", "evidence_source": "RESEARCH:DOT_HS_811_666_Sec5.13.1.2_p215", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                    {"idea_id": "IDEA-FP-I2", "source_method": "P3-1 第一性原理", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F2"], "target_part_nos": ["CMP-IP-SHELLC-01"], "description": "非A面隐蔽风道与壳体(10.40kg)采用Trexel MuCell氮气微发泡注塑(PP-TD20降密+缩周期, 减重25%且模具成本持平, Sec.5.13.1.2 p.216)", "estimated_saving_pct": 0.0404, "saving_derivation": "CALC:0.25*MAT_CI(CMP-IP-SHELLC-01)", "overlap_cluster_id": "CLUSTER-MUCELL-IP", "evidence_source": "RESEARCH:DOT_HS_811_666_Sec5.13.1.2_p216", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                    {"idea_id": "IDEA-FP-I3", "source_method": "P3-1 第一性原理", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F2"], "target_part_nos": ["CMP-IP-SHELLA-01"], "description": "A面面板采用模内微纹免喷涂PC-ABS树脂直出(仅优化A面喷涂工艺，严格保持FMVSS 201头碰吸能厚度不变)", "estimated_saving_pct": 0.0246, "saving_derivation": "CALC:FINISH_CI(CMP-IP-SHELLA-01)", "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I1#2", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                ],
            },
            "P3-2": {
                "method_name": "P3-2 TRIZ矛盾与裁剪",
                "ammo_pack": {"targets": ["F1", "F2", "H1"]},
                "reasoning_matrix": ["TRIZ #5 合并消除分体支架焊装累积误差", "#31 多孔材料微发泡化解注塑壁厚减重与缩痕翘曲矛盾"],
                "ideas": [
                    {"idea_id": "IDEA-TRIZ-I1", "source_method": "P3-2 TRIZ", "optimization_level": "L2跨组件架构级", "target_fn_ids": ["F1", "H1"], "target_part_nos": ["CMP-IP-CCB-01"], "description": "应用#5合并与裁剪法则B：压铸横梁铸入全部支架特征，虽消除焊装夹具误差但Mg原料单价溢价致总成本净增", "estimated_saving_pct": -0.0401, "saving_derivation": "CALC:-15.43/385.0 (镁合金原料溢价致净增本)", "overlap_cluster_id": "CLUSTER-MG-BEAM", "evidence_source": "SOP:SOP-I2#2.3", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                    {"idea_id": "IDEA-TRIZ-I2", "source_method": "P3-2 TRIZ", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F2"], "target_part_nos": ["CMP-IP-SHELLC-01"], "description": "应用#31多孔材料 + #17空间维数变化：非A面壳壁内部微孔化同时结合三维薄壁筋格消除翘曲", "estimated_saving_pct": 0.0480, "saving_derivation": "CALC:0.18*CI(CMP-IP-SHELLC-01)", "overlap_cluster_id": "CLUSTER-MUCELL-IP", "evidence_source": "SOP:SOP-I2#2.3", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                    {"idea_id": "IDEA-TRIZ-I3", "source_method": "P3-2 TRIZ", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F3"], "target_part_nos": ["BOP-IP-CLUSTER-01", "BOP-IP-AUDIO-01"], "description": "应用#31多孔材料对仪表与音频隐蔽外壳实施微发泡注塑减重25%(Sec.5.13.1.2)", "estimated_saving_pct": 0.0136, "saving_derivation": "CALC:0.04*(CI(BOP-IP-CLUSTER-01)+CI(BOP-IP-AUDIO-01))", "overlap_cluster_id": "STANDALONE", "evidence_source": "RESEARCH:DOT_HS_811_666_Sec5.13.1.2_p216", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                ],
            },
            "P3-3": {
                "method_name": "P3-3 竞品拆解对标",
                "has_physical_teardown_report": False,
                "ammo_pack": {"targets": ["F1", "F2", "F3"]},
                "reasoning_matrix": ["依据 NHTSA Sec.5.13.1 公开项目(GM/Honda FCX/Ford Escape)路线对比并挂 YS_NO_TEARDOWN_TRUTH"],
                "ideas": [
                    {"idea_id": "IDEA-BM-I1", "source_method": "P3-3 竞品对标", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F2"], "target_part_nos": ["CMP-IP-SHELLC-01"], "description": "对标Ford Escape与VW Touran量产方案，非A面饰板/风道直接采用MuCell工艺降低Raw料与锁模吨位", "estimated_saving_pct": 0.0404, "saving_derivation": "CALC:0.25*MAT_CI(CMP-IP-SHELLC-01)", "overlap_cluster_id": "CLUSTER-MUCELL-IP", "evidence_source": "RESEARCH:DOT_HS_811_666_Sec5.13_p214", "yellow_signs": ["YS_NO_TEARDOWN_TRUTH"]},
                    {"idea_id": "IDEA-BM-I2", "source_method": "P3-3 竞品对标", "optimization_level": "L2跨组件架构级", "target_fn_ids": ["F1", "H1"], "target_part_nos": ["CMP-IP-CCB-01"], "description": "对标2008 Honda FCX与GM Epsilon镁铸横梁方案，高轻量化但BOM成本高于钢梁(+$15.43/veh)", "estimated_saving_pct": -0.0401, "saving_derivation": "CALC:-15.43/385.0 (对标高轻量化但增本待淘汰)", "overlap_cluster_id": "CLUSTER-MG-BEAM", "evidence_source": "RESEARCH:DOT_HS_811_666_Sec5.13.1.2_p215", "yellow_signs": ["YS_NO_TEARDOWN_TRUTH"]},
                    {"idea_id": "IDEA-BM-I3", "source_method": "P3-3 竞品对标", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F3"], "target_part_nos": ["BOP-IP-CLUSTER-01"], "description": "对标LCD/AM-OLED超薄无机械指针仪表集群(当前供应链单价高企，留待P4经济性评估)", "estimated_saving_pct": -0.1000, "saving_derivation": "CALC:COST_DELTA(160,251.37,913.74) (OLED仪表溢价致净增本)", "overlap_cluster_id": "DROP-DISPLAY", "evidence_source": "RESEARCH:DOT_HS_811_666_Sec5.13.1.2_p217", "yellow_signs": ["YS_NO_TEARDOWN_TRUTH"]},
                ],
            },
            "P3-4": {
                "method_name": "P3-4 DFMA与ECRS",
                "ammo_pack": {"targets": ["F1", "F2", "F3"]},
                "reasoning_matrix": ["ECRS简化A面装饰喷漆与隐蔽风道合并合装"],
                "ideas": [
                    {"idea_id": "IDEA-DFMA-I1", "source_method": "P3-4 DFMA+ECRS", "optimization_level": "L2跨组件架构级", "target_fn_ids": ["F1", "F2", "F3"], "target_part_nos": ["PROC-ASSY-ACCORD-IP-01-ASSY"], "description": "【ECRS-重排合并】将风道气密夹紧与仪表总成下线光学/电检台架整合，实现单侧Z向模组滑入合装", "estimated_saving_pct": 0.0010, "saving_derivation": "CALC:0.20*CI(PROC-ASSY-ACCORD-IP-01-ASSY)", "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I4#2.2", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                    {"idea_id": "IDEA-DFMA-I2", "source_method": "P3-4 DFMA+ECRS", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F2"], "target_part_nos": ["CMP-IP-SHELLA-01"], "description": "【ECRS-取消】A面本体切模内细蚀纹PC-ABS取消外包喷漆工序与烘干能耗", "estimated_saving_pct": 0.0246, "saving_derivation": "CALC:FINISH_CI(CMP-IP-SHELLA-01)", "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I4#2.2", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                    {"idea_id": "IDEA-DFMA-I3", "source_method": "P3-4 DFMA+ECRS", "optimization_level": "L2跨组件架构级", "target_fn_ids": ["F2"], "target_part_nos": ["CMP-IP-SHELLC-01", "SUB-IP-PLASTIC-01"], "description": "【ECRS-合并】通过3+1最小零件判据将非A面风道与隐蔽下壳半壳摩擦焊一体成型", "estimated_saving_pct": 0.0008, "saving_derivation": "CALC:0.35*CI(PROC-SUB-IP-PLASTIC-01)", "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I4#2.1", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                ],
            },
            "P3-5": {
                "method_name": "P3-5 材工切换与平台化",
                "ammo_pack": {"targets": ["F2", "F1", "F3"]},
                "reasoning_matrix": ["PP-TD20微发泡低吨位注塑降机台费用", "钢制横梁高价值PROTECT通道仅允许排样提效保安全截面"],
                "ideas": [
                    {"idea_id": "IDEA-MPS-I1", "source_method": "P3-5 材工平台", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F2"], "target_part_nos": ["CMP-IP-SHELLC-01"], "description": "【工艺切换】非A面PP-TD20切MuCell发泡注塑并缩小注塑机锁模吨位，缩短冷却节拍15%", "estimated_saving_pct": 0.0562, "saving_derivation": "CALC:0.25*MAT_CI(CMP-IP-SHELLC-01)+0.15*PROC_CI(CMP-IP-SHELLC-01)", "overlap_cluster_id": "CLUSTER-MUCELL-IP", "evidence_source": "SOP:SOP-I5#2", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                    {"idea_id": "IDEA-MPS-I2", "source_method": "P3-5 材工平台", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F1"], "target_part_nos": ["CMP-IP-CCB-01"], "action_type": "yield_nesting", "description": "【排样提效】在保持电泳黑防腐等级与FMVSS安全截面不变前提下，对钢梁冲压支架坯料实施套裁排样提升利用率5%", "estimated_saving_pct": 0.0052, "saving_derivation": "CALC:0.05*MAT_CI(CMP-IP-CCB-01)", "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I5#2", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                    {"idea_id": "IDEA-MPS-I3", "source_method": "P3-5 材工平台", "optimization_level": "L3穿透单件级", "target_fn_ids": ["F3"], "target_part_nos": ["BOP-IP-AUDIO-01"], "description": "【BOP平台共件】音频娱乐主机与同平台中控实现统一尺寸安装卡扣与标准接插件", "estimated_saving_pct": 0.0131, "saving_derivation": "CALC:0.08*CI(BOP-IP-AUDIO-01)", "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I5#2.2", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
                ],
            },
        }
    }

    p4 = {
        "weights": [0.30, 0.25, 0.20, 0.15, 0.10],
        "baseline_summary": "2011 Honda Accord 仪表板总成基线 (31.90 kg: 钢制横梁11.88kg + A/C面塑料14.10kg + 仪表音频5.92kg)",
        "evaluations": [
            {"idea_id": "IDEA-FP-I1", "scores": [2, 4, 3, 3, 5], "final_decision": "DROP (淘汰)", "proposal_group": "镁横梁单车成本净增$15.43(Fig.216)仅适极高轻量化需求"},
            {"idea_id": "IDEA-FP-I2", "scores": [5, 5, 5, 4, 4], "final_decision": "YES (→PROP-I1)", "proposal_group": "非A面MuCell微发泡减重25%且模具中性(Cost-neutral)"},
            {"idea_id": "IDEA-FP-I3", "scores": [4, 4, 4, 4, 4], "final_decision": "YES (→PROP-I2)", "proposal_group": "A面免喷涂模内蚀纹取消喷涂降本包"},
            {"idea_id": "IDEA-TRIZ-I1", "scores": [2, 4, 3, 3, 5], "final_decision": "DROP (淘汰)", "proposal_group": "镁铸横梁集成路线同归属高成本路线，本期DROP"},
            {"idea_id": "IDEA-TRIZ-I2", "scores": [4, 5, 5, 4, 4], "final_decision": "MERGE (→PROP-I1)", "proposal_group": "三维薄壁筋+微发泡抗翘曲并入PROP-I1"},
            {"idea_id": "IDEA-TRIZ-I3", "scores": [3, 5, 5, 4, 4], "final_decision": "MERGE (→PROP-I1)", "proposal_group": "仪表音频外壳MuCell并入PROP-I1微发泡工程包"},
            {"idea_id": "IDEA-BM-I1", "scores": [4, 5, 5, 4, 4], "final_decision": "MERGE (→PROP-I1)", "proposal_group": "量产风道微发泡标杆并入PROP-I1"},
            {"idea_id": "IDEA-BM-I2", "scores": [2, 4, 3, 3, 4], "final_decision": "DROP (淘汰)", "proposal_group": "高成本镁横梁暂不入围降本组合"},
            {"idea_id": "IDEA-BM-I3", "scores": [1, 4, 1, 2, 4], "final_decision": "DROP (淘汰)", "proposal_group": "OLED显示单价高企不具商业竞争力(Sec.5.13.1.2 p.217)"},
            {"idea_id": "IDEA-DFMA-I1", "scores": [3, 5, 4, 4, 5], "final_decision": "YES (→PROP-I3)", "proposal_group": "Z向模组滑入与下线并发检测提效"},
            {"idea_id": "IDEA-DFMA-I2", "scores": [4, 4, 4, 4, 5], "final_decision": "MERGE (→PROP-I2)", "proposal_group": "免喷漆工序消减并入PROP-I2"},
            {"idea_id": "IDEA-DFMA-I3", "scores": [3, 4, 4, 4, 5], "final_decision": "MERGE (→PROP-I1)", "proposal_group": "非A面风道壳体一体合并并入PROP-I1"},
            {"idea_id": "IDEA-MPS-I1", "scores": [5, 5, 4, 4, 4], "final_decision": "YES (→PROP-I1)", "proposal_group": "低锁模吨位MuCell工艺提速降本并入PROP-I1"},
            {"idea_id": "IDEA-MPS-I2", "scores": [2, 4, 5, 5, 4], "final_decision": "YES (→PROP-I3)", "proposal_group": "干区隐蔽骨架套裁排样提效5%并保持电泳与安全截面不变"},
            {"idea_id": "IDEA-MPS-I3", "scores": [3, 5, 5, 5, 4], "final_decision": "MERGE (→PROP-I3)", "proposal_group": "音频主机平台卡扣共件并入PROP-I3"},
        ],
        "fmea_rows": [
            # Intentionally S=9, O=2, D=3 (RPN=54 < 70) -> Official AIAG-VDA AP=M + SAFETY-HOLD(S>=9&O>=2) -> effective_gate_level=H!
            {"fmea_id": "FMEA-I1", "fn_id": "F2", "carrier": "CMP-IP-SHELLA-01 / SHELL C", "linked_idea_ids": ["IDEA-FP-I2", "IDEA-FP-I3", "IDEA-TRIZ-I2", "IDEA-BM-I1", "IDEA-DFMA-I2", "IDEA-DFMA-I3", "IDEA-MPS-I1"], "failure_mode": "FMVSS 201 乘员头碰冲击加速度超标或材料碎裂", "failure_cause": "PC-ABS免喷涂牌号低温韧性波动或微发泡误用至碰撞吸能边界", "S": 9, "O": 2, "D": 3, "current_controls": "头碰冲击CAE+台架点验", "vave_risk_req": "严禁在FMVSS 201头碰A面区域应用微发泡，须过-30℃头碰冲击DV", "related_proposal": "PROP-I1/I2", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
            {"fmea_id": "FMEA-I2", "fn_id": "F1", "carrier": "CMP-IP-CCB-01 / PROC-ASSY-ACCORD-IP-01-ASSY", "linked_idea_ids": ["IDEA-DFMA-I1", "IDEA-MPS-I2"], "failure_mode": "钢横梁坯料拼焊偏斜或Z向合装硬点振颤", "failure_cause": "套裁坯料轧制纹理变化或模组滑入定位偏差", "S": 9, "O": 2, "D": 3, "current_controls": "拉伸与焊接三坐标检具", "vave_risk_req": "须确保不改变转向管柱FMVSS冻结硬点与钢梁冲压焊接熔深", "related_proposal": "PROP-I3", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
            {"fmea_id": "FMEA-I3", "fn_id": "F3", "carrier": "BOP-IP-CLUSTER-01 / BOP-IP-AUDIO-01", "linked_idea_ids": ["IDEA-TRIZ-I3", "IDEA-MPS-I3"], "failure_mode": "主机卡扣共件共振异响或显示壳体变形", "failure_cause": "微发泡壳体刚度匹配误差或卡扣预紧力波动", "S": 7, "O": 2, "D": 3, "current_controls": "NVH振动台架+装配插拔力检验", "vave_risk_req": "须通过85℃热老化与随机振动NVH台架试验", "related_proposal": "PROP-I1/I3", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
        ],
    }
    return p2, p3, p4


def _run_e2e(run_id: str, xlsx_path: str, payload_builder, log_lines: list[str], final_dir: str) -> str:
    run_dir = os.path.join(VERIFY_DIR, run_id)
    shutil.rmtree(run_dir, ignore_errors=True)
    exec_logged([PY, ORCH_SCRIPT, "init", "--run-dir", run_dir, "--final-dir", final_dir, "--input", xlsx_path], log_lines)
    exec_logged([PY, P0_SCRIPT, "--input", xlsx_path, "--run-dir", run_dir], log_lines)
    exec_logged([PY, QA_SCRIPT, "--phase", "P0", "--run-dir", run_dir], log_lines)
    exec_logged([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P0"], log_lines)

    exec_logged([PY, ORCH_SCRIPT, "check-unlock", "--run-dir", run_dir, "--phase", "P1"], log_lines)
    exec_logged([PY, P1_SCRIPT, "--run-dir", run_dir], log_lines)
    exec_logged([PY, QA_SCRIPT, "--phase", "P1", "--run-dir", run_dir], log_lines)
    exec_logged([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P1"], log_lines)

    with open(os.path.join(run_dir, "P1", "p1_cost_baseline.json"), "r", encoding="utf-8") as fp:
        p1 = json.load(fp)
    p2, p3, p4 = payload_builder(p1)

    exec_logged([PY, ORCH_SCRIPT, "check-unlock", "--run-dir", run_dir, "--phase", "P2"], log_lines)
    p2_in = os.path.join(run_dir, "P2", "_p2_input.json")
    with open(p2_in, "w", encoding="utf-8") as fp:
        json.dump(p2, fp, ensure_ascii=False, indent=2)
    exec_logged([PY, P2_SCRIPT, "--run-dir", run_dir, "--p2-input", p2_in], log_lines)
    exec_logged([PY, QA_SCRIPT, "--phase", "P2", "--run-dir", run_dir], log_lines)
    exec_logged([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P2"], log_lines)

    exec_logged([PY, ORCH_SCRIPT, "check-unlock", "--run-dir", run_dir, "--phase", "P3"], log_lines)
    p3_in = os.path.join(run_dir, "P3", "_p3_input.json")
    with open(p3_in, "w", encoding="utf-8") as fp:
        json.dump(p3, fp, ensure_ascii=False, indent=2)
    exec_logged([PY, P3_SCRIPT, "--run-dir", run_dir, "--p3-input", p3_in], log_lines)
    exec_logged([PY, QA_SCRIPT, "--phase", "P3", "--run-dir", run_dir], log_lines)
    exec_logged([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P3"], log_lines)

    exec_logged([PY, ORCH_SCRIPT, "check-unlock", "--run-dir", run_dir, "--phase", "P4"], log_lines)
    p4_in = os.path.join(run_dir, "P4", "_p4_input.json")
    with open(p4_in, "w", encoding="utf-8") as fp:
        json.dump(p4, fp, ensure_ascii=False, indent=2)
    exec_logged([PY, P4_SCRIPT, "--run-dir", run_dir, "--p4-input", p4_in, "--final-dir", final_dir], log_lines)
    exec_logged([PY, QA_SCRIPT, "--phase", "ALL", "--run-dir", run_dir, "--final-dir", final_dir], log_lines)
    exec_logged([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P4"], log_lines)
    return run_dir


def main() -> int:
    os.makedirs(INPUTS_DIR, exist_ok=True)
    shutil.rmtree(HET_FINAL_DIR, ignore_errors=True)
    log_lines: list[str] = ["=== VAVE UPGRADE VERIFICATION SUITE START ==="]

    # ------------------------------------------------------------------
    # PART A: Heterogeneous De-Overfitting Verification (2 diverse BOMs)
    # ------------------------------------------------------------------
    print("[PART A] 去过拟合异构泛化测试 (4层电气线束 BOM + 3层混材仪表板 BOM) ...")
    het1_xlsx = os.path.join(INPUTS_DIR, "het1_accord_4layer_electrics.xlsx")
    het2_xlsx = os.path.join(INPUTS_DIR, "het2_accord_ip_assembly.xlsx")
    _create_het1_electrics_xlsx(het1_xlsx)
    _create_het2_ip_xlsx(het2_xlsx)

    r_h1 = _run_e2e("het_4layer_electrics", het1_xlsx, _het1_payloads, log_lines, HET_FINAL_DIR)
    with open(os.path.join(r_h1, "P4", "final_manifest.json"), "r", encoding="utf-8") as fp:
        m1 = json.load(fp)
    assert "YS_GENERIC_SUBASSY_RATE" in m1["yellow_signs_active"], "4层电气线束应触发 YS_GENERIC_SUBASSY_RATE"
    assert m1["final_shortlisted_count"] == 12 and m1["final_reject_count"] == 0 and m1["final_drop_count"] == 0
    wb_h1 = openpyxl.load_workbook(m1["deliverables"]["xlsx"], data_only=False)
    ws_h1 = wb_h1["入围降本提案与风险控制合并表"]
    all_paths_h1 = "\n".join(str(ws_h1.cell(r, 13).value or "") for r in range(7, ws_h1.max_row + 1))
    assert "L1:ASSY-ACCORD-ELEC-01" in all_paths_h1 and "L4:CMP-HARN-INT-01" in all_paths_h1, "未验证到 L1->L2->L3->L4 四层路径"
    print(f"  -> PASS [异构1: 4层电气线束] 入围={m1['final_shortlisted_count']}条, 4层BOM路径与通用组装黄签校验通过")

    r_h2 = _run_e2e("het_ip_magnesium_polymer", het2_xlsx, _het2_ip_payloads, log_lines, HET_FINAL_DIR)
    with open(os.path.join(r_h2, "P4", "final_manifest.json"), "r", encoding="utf-8") as fp:
        m2 = json.load(fp)
    with open(os.path.join(r_h2, "P4", "p4_fmea_baseline.json"), "r", encoding="utf-8") as fp:
        fmea_h2 = json.load(fp)
    fmea_i1 = next(f for f in fmea_h2["fmea_rows"] if f["fmea_id"] == "FMEA-I1")
    assert (
        fmea_i1["rpn"] == 54
        and fmea_i1["ap_level"] == "M"
        and fmea_i1["safety_policy_gate"].startswith("SAFETY-HOLD")
        and fmea_i1["effective_gate_level"] == "H"
    ), f"AIAG-VDA S=9,O=2,D=3(RPN=54) 三轨门禁须为 官方AP=M + SAFETY-HOLD + 综合门禁H，实得: {fmea_i1}"
    print(f"  -> PASS [异构2: 3层混材仪表板] 入围={m2['final_shortlisted_count']}条, AIAG-VDA 三轨门禁(AP=M｜企标强控H, RPN=54) 校验通过")

    # ------------------------------------------------------------------
    # PART B: Anti-Contamination Adversarial Tests (3 injections)
    # ------------------------------------------------------------------
    print("[PART B] 防污染对抗注入测试 (示例泄露 / 跨run_id路径 / 未验签草稿篡改) ...")

    # Adv 1: Example part_no & domain term injection into P3 -> QA-P3-06 must FAIL (RC=2)
    adv1 = os.path.join(VERIFY_DIR, "adv_leak_test")
    shutil.rmtree(adv1, ignore_errors=True)
    shutil.copytree(r_h1, adv1)
    # Update gate_report run_id in P0..P2 to match adv1 so only leak assertion fails!
    for ph in ("P0", "P1", "P2"):
        gp = os.path.join(adv1, ph, "gate_report.json")
        with open(gp, "r", encoding="utf-8") as fp:
            gd = json.load(fp)
        gd["run_id"] = "adv_leak_test"
        with open(gp, "w", encoding="utf-8") as fp:
            json.dump(gd, fp, ensure_ascii=False, indent=2)
    p36_p = os.path.join(adv1, "P3", "p3_6_convergence_pool.json")
    with open(p36_p, "r", encoding="utf-8") as fp:
        p36_adv = json.load(fp)
    p36_adv["ideas"][0]["description"] += "（参考历史件号 CMP-LATCH-PAWL-01 与 电动门锁 经验）"
    with open(p36_p, "w", encoding="utf-8") as fp:
        json.dump(p36_adv, fp, ensure_ascii=False, indent=2)
    exec_logged([PY, QA_SCRIPT, "--phase", "P3", "--run-dir", adv1], log_lines, expect_rc=2)
    with open(os.path.join(adv1, "P3", "gate_report.json"), "r", encoding="utf-8") as fp:
        g_adv1 = json.load(fp)
    qa_p3_06 = next(a for a in g_adv1["assertions"] if a["id"] == "QA-P3-06")
    assert qa_p3_06["status"] == "FAIL", f"未拦截注入示例污染: {qa_p3_06}"
    print("  -> PASS [对抗1] 注入历史件号/门锁术语被 QA-P3-06 精准拦截为 FAIL (RC=2)")

    # Adv 2: Cross-run path read & outputs/final path read -> CONTAMINATION_BLOCKED (RC=2)
    adv2 = os.path.join(VERIFY_DIR, "adv_path_isolation")
    shutil.rmtree(adv2, ignore_errors=True)
    shutil.copytree(r_h1, adv2)
    cross_p2 = os.path.join(ROOT, "outputs", "audit_trail", "e2e_elatch_v4", "P2", "_p2_input.json")
    proc_c1 = exec_logged([PY, P2_SCRIPT, "--run-dir", adv2, "--p2-input", cross_p2], log_lines, expect_rc=2)
    assert "CONTAMINATION_BLOCKED" in proc_c1.stdout
    cross_final = m1["deliverables"]["md"]
    proc_c2 = exec_logged([PY, P2_SCRIPT, "--run-dir", adv2, "--p2-input", cross_final], log_lines, expect_rc=2)
    assert "CONTAMINATION_BLOCKED" in proc_c2.stdout
    print("  -> PASS [对抗2] 跨 run_id 路径与历史 final/ 路径读取均被 CONTAMINATION_BLOCKED 阻断 (RC=2)")

    # Adv 3: Unsigned/tampered P1 draft bypass -> check-unlock & P2 both blocked (RC=2)
    adv3 = os.path.join(VERIFY_DIR, "adv_draft_tamper")
    shutil.rmtree(adv3, ignore_errors=True)
    shutil.copytree(r_h1, adv3)
    for ph in ("P0", "P1"):
        gp = os.path.join(adv3, ph, "gate_report.json")
        with open(gp, "r", encoding="utf-8") as fp:
            gd = json.load(fp)
        gd["run_id"] = "adv_draft_tamper"
        with open(gp, "w", encoding="utf-8") as fp:
            json.dump(gd, fp, ensure_ascii=False, indent=2)
    p1_p = os.path.join(adv3, "P1", "p1_cost_baseline.json")
    with open(p1_p, "r", encoding="utf-8") as fp:
        p1_tamper = json.load(fp)
    p1_tamper["lines"][0]["note"] = "TAMPERED_UNSIGNED_DRAFT"
    with open(p1_p, "w", encoding="utf-8") as fp:
        json.dump(p1_tamper, fp, ensure_ascii=False, indent=2)
    exec_logged([PY, ORCH_SCRIPT, "check-unlock", "--run-dir", adv3, "--phase", "P2"], log_lines, expect_rc=2)
    proc_c3 = exec_logged([PY, P2_SCRIPT, "--run-dir", adv3, "--p2-input", os.path.join(adv3, "P2", "_p2_input.json")], log_lines, expect_rc=2)
    assert "CONTAMINATION_BLOCKED" in proc_c3.stdout
    print("  -> PASS [对抗3] 上游草稿篡改绕过被哈希血缘门禁 100% 阻断 (RC=2)")

    # ------------------------------------------------------------------
    # PART C: Full Existing Regression Suite (including outputs/final cleanup & regen)
    # ------------------------------------------------------------------
    print("[PART C] 全量既有回归验收 (run_smoke_tests.py) ...")
    final_dir = os.path.join(ROOT, "outputs", "final")
    shutil.rmtree(final_dir, ignore_errors=True)
    exec_logged([PY, SMOKE_SCRIPT], log_lines, expect_rc=0)
    print("  -> PASS [回归套件] ALL 6 ACCEPTANCE CHECKS PASSED!")

    log_path = os.path.join(VERIFY_DIR, "run.log")
    with open(log_path, "w", encoding="utf-8") as fp:
        fp.write("\n".join(log_lines) + "\n")
    print(f"\nALL UPGRADE VERIFICATION CHECKS PASSED! Log written to {log_path}")
    return 0


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
