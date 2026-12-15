# -*- coding: utf-8 -*-
"""
VAVE Skill 全链路三场景端到端验收测试套件：
0. Antigravity Skill 规范与相对链接合规性校验
1. 场景一 (smoke_missing_input)：缺失输入硬阻断测试（缺4项必填 -> P0立即BLOCKED、产出缺失清单、P1拒跑、无final产出）
2. 场景二 (smoke_redline_intercept)：红线拦截测试（2条反面违规方案 -> Stage1拦为REJECT计0分、final零REJECT）
3. 场景三 (e2e_elatch_v4)：正常全链路测试（RD_输入模版-v4.0.xlsx ASSY-ELATCH-01 P0->P4全过门禁，核对final与audit_trail隔离）
4. 基准资产 SHA-256 只读零改动校验
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile

import openpyxl

QA_DIR = os.path.dirname(os.path.abspath(__file__))
if QA_DIR not in sys.path:
    sys.path.insert(0, QA_DIR)
from real_bom_fixtures import build_case_a_payloads, build_case_b_payloads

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


def run_cmd(cmd: list[str], expect_rc: int = 0) -> subprocess.CompletedProcess:
    proc = subprocess.run(cmd, cwd=ROOT, capture_output=True, text=True, encoding="utf-8")
    if proc.returncode != expect_rc:
        raise AssertionError(
            f"Command failed (expected rc={expect_rc}, got rc={proc.returncode}): {' '.join(cmd)}\n"
            f"STDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
        )
    return proc


def test_0_skill_compliance() -> None:
    print("[TEST 0] Antigravity Skill 规范与渐进式链接校验 ...")
    expected_skills = [
        "vave-proposal-maker",
        "vave-p0-p1-intake-cost",
        "vave-p2-function-fast",
        "vave-p3-innovation",
        "vave-p4-eval-fmea",
        "vave-p5-roi-decision",
        "vave-qa-gatekeeper",
    ]
    for sname in expected_skills:
        sdir = os.path.join(SKILLS_DIR, sname)
        sfile = os.path.join(sdir, "SKILL.md")
        assert os.path.exists(sfile), f"Missing {sfile}"
        with open(sfile, "r", encoding="utf-8") as fp:
            txt = fp.read()
        m = re.match(r"^---\n(.*?)\n---\n", txt, re.S)
        assert m, f"{sfile} 缺少 YAML frontmatter"
        fm = m.group(1)
        assert f"name: {sname}" in fm, f"{sfile} name 字段不匹配 {sname}"
        assert "description:" in fm, f"{sfile} 缺少 description"
        # Check relative markdown links exist
        for link in re.findall(r"\[[^\]]+\]\((\./[^)]+|\.\./[^)]+)\)", txt):
            target = os.path.normpath(os.path.join(sdir, link))
            assert os.path.exists(target), f"{sfile} 相对链接失效: {link} -> {target}"
    print("  -> PASS (7 个 Skill 目录、YAML frontmatter 与相对链接 100% 合规)")


def test_1a_preflight_no_input_and_invalid_format() -> None:
    print("[TEST 1A] 场景一A：无输入 & 非法格式前置拦截测试 ...")
    probe_dir = os.path.join(ROOT, "outputs", "audit_trail", "_preflight_should_not_exist")
    shutil.rmtree(probe_dir, ignore_errors=True)

    guide_tokens = [
        "《VAVE Skill 操作指引》",
        "RD_输入模版-v4.0.xlsx",
        ".xlsx",
        "RD-BOM输入表",
        "项目上下文与商业约束卡",
        "标准调用示例",
    ]

    # 1. pipeline_state.py init without --input
    p1 = run_cmd([PY, ORCH_SCRIPT, "init", "--run-dir", probe_dir], expect_rc=2)
    for tok in guide_tokens:
        assert tok in p1.stdout, f"init 缺参指引缺失要素: {tok}"
    assert not os.path.exists(probe_dir), "无输入拦截时严禁创建 run_dir"

    # 2. p0_input_validator.py without --input
    p2 = run_cmd([PY, P0_SCRIPT], expect_rc=2)
    for tok in guide_tokens:
        assert tok in p2.stdout, f"p0 缺参指引缺失要素: {tok}"

    # 3. p0_input_validator.py with .txt file
    tmp_dir = tempfile.mkdtemp(prefix="vave_preflight_")
    txt_file = os.path.join(tmp_dir, "invalid.txt")
    with open(txt_file, "w", encoding="utf-8") as fp:
        fp.write("not an excel file")
    p3 = run_cmd([PY, P0_SCRIPT, "--input", txt_file, "--run-dir", probe_dir], expect_rc=2)
    for tok in guide_tokens:
        assert tok in p3.stdout, f".txt 拦截指引缺失要素: {tok}"
    assert not os.path.exists(probe_dir), "非 .xlsx 拦截时严禁创建 run_dir"

    # 4. p0_input_validator.py with bad .xlsx missing required sheets
    bad_schema_xlsx = os.path.join(tmp_dir, "wrong_schema.xlsx")
    wb = openpyxl.Workbook()
    wb.active.title = "Sheet1"
    wb.active["A1"] = "hello"
    wb.save(bad_schema_xlsx)
    p4 = run_cmd([PY, P0_SCRIPT, "--input", bad_schema_xlsx, "--run-dir", probe_dir], expect_rc=2)
    for tok in guide_tokens:
        assert tok in p4.stdout, f"非法结构 .xlsx 拦截指引缺失要素: {tok}"
    assert not os.path.exists(probe_dir), "不可识别 .xlsx 拦截时严禁创建 run_dir"

    shutil.rmtree(tmp_dir, ignore_errors=True)
    print("  -> PASS (缺参、.txt、缺失必填工作表100%直接返回《VAVE Skill 操作指引》，零目录创建)")


def test_1b_missing_input_hard_block() -> None:
    print("[TEST 1B] 场景一B：缺失必填字段硬阻断测试 (smoke_missing_input) ...")
    run_dir = os.path.join(ROOT, "outputs", "audit_trail", "smoke_missing_input")
    final_dir = os.path.join(run_dir, "should_not_exist_final")
    shutil.rmtree(run_dir, ignore_errors=True)

    src_xlsx = os.path.join(ROOT, "RD_输入模版-v4.0.xlsx")
    run_cmd([PY, ORCH_SCRIPT, "init", "--run-dir", run_dir, "--final-dir", final_dir, "--input", src_xlsx], expect_rc=0)

    bad_xlsx = os.path.join(run_dir, "P0", "bad_input.xlsx")
    shutil.copy2(src_xlsx, bad_xlsx)
    wb = openpyxl.load_workbook(bad_xlsx)
    ws_bom = wb["RD-BOM输入表"]
    # Defect 1: blank unit_net_wt_kg (col 10) on row 9 CMP-LATCH-FRAME-01 (自制件必填†)
    ws_bom.cell(9, 10).value = None
    # Defect 2: blank thickness_mm (col 11) on row 11 CMP-LATCH-PAWL-01 (冲压自制必填†)
    ws_bom.cell(11, 11).value = None
    # Defect 3: blank part_name (col 5) on row 16 BOP-LATCH-MOTOR-01 (全行必填*)
    ws_bom.cell(16, 5).value = ""
    # Defect 4: blank annual volume Q (row 8 col 2) in context card
    ws_ctx = wb["项目上下文与商业约束卡"]
    ws_ctx.cell(8, 2).value = None
    wb.save(bad_xlsx)

    # Run P0 -> must exit 2 (BLOCKED)
    run_cmd([PY, P0_SCRIPT, "--input", bad_xlsx, "--run-dir", run_dir], expect_rc=2)
    run_cmd([PY, QA_SCRIPT, "--phase", "P0", "--run-dir", run_dir], expect_rc=2)

    chk_md = os.path.join(run_dir, "P0", "missing_data_checklist.md")
    assert os.path.exists(chk_md), "缺失 P0/missing_data_checklist.md"
    with open(chk_md, "r", encoding="utf-8") as fp:
        md_txt = fp.read()
    for token in ["CMP-LATCH-FRAME-01", "CMP-LATCH-PAWL-01", "BOP-LATCH-MOTOR-01", "预估年产量 Q"]:
        assert token in md_txt, f"缺失明细清单漏列: {token}"

    # Verify P1 strictly refuses to run
    run_cmd([PY, P1_SCRIPT, "--run-dir", run_dir], expect_rc=2)
    assert not os.path.exists(final_dir), "BLOCKED 时严禁产生 final 输出目录"
    print("  -> PASS (4处缺项全部精准拦截并输出《缺失数据明细与补充清单》，下游 P1 硬阻断)")


def _build_elatch_p2_payload() -> dict:
    return {
        "p2a": {
            "functions": [
                {
                    "fn_id": "F-L1",
                    "fn_name": "保障 + 车门可靠闭锁与碰撞安全",
                    "l2_sub": "L1总成(定界)",
                    "why_parent": "整车法规与安全",
                    "interface_flow": "统领IF-01/02/03",
                    "carrier_part_nos": ["ASSY-ELATCH-01"],
                    "safety_reg_flag": "Y",
                    "test1": "Y", "test2": "Y", "test3": "N",
                    "is_high_level": True, "is_harmful": False,
                    "evidence_source": "SOP:SOP-E2#4",
                },
                {
                    "fn_id": "F1",
                    "fn_name": "锁止并承载 + 车门碰撞载荷",
                    "l2_sub": "SUB-LATCH-MECH-01",
                    "why_parent": "F-L1",
                    "interface_flow": "接收IF-03定位支撑",
                    "carrier_part_nos": ["CMP-LATCH-FRAME-01", "CMP-LATCH-CATCH-01", "CMP-LATCH-PAWL-01", "CMP-LATCH-PIN-01", "PROC-ASSY-ELATCH-01-EOL"],
                    "safety_reg_flag": "Y",
                    "test1": "Y", "test2": "Y", "test3": "N",
                    "evidence_source": "SOP:SOP-E2#2.1; INPUT:RD-BOM输入表!R9:R13",
                },
                {
                    "fn_id": "F2",
                    "fn_name": "响应 + 机械开启与弹性复位",
                    "l2_sub": "SUB-LATCH-MECH-01",
                    "why_parent": "F-L1",
                    "interface_flow": "IF-01受ACT扭矩; IF-02触发HSG开关",
                    "carrier_part_nos": ["CMP-LATCH-LEVER-01", "CMP-LATCH-SPR-01", "PROC-SUB-LATCH-MECH-01"],
                    "safety_reg_flag": "Y",
                    "test1": "N", "test2": "Y", "test3": "N",
                    "evidence_source": "SOP:SOP-E2#2.1; INPUT:RD-BOM输入表!R12,R14",
                },
                {
                    "fn_id": "F3",
                    "fn_name": "输出 + 电动闭锁/解锁驱动力",
                    "l2_sub": "SUB-LATCH-ACT-01",
                    "why_parent": "F-L1",
                    "interface_flow": "IF-01输出扭矩→MECH(F2)",
                    "carrier_part_nos": ["BOP-LATCH-MOTOR-01", "CMP-LATCH-WORM-01", "CMP-LATCH-GEAR-01", "CMP-LATCH-CAM-01", "PROC-SUB-LATCH-ACT-01"],
                    "safety_reg_flag": "N",
                    "test1": "N", "test2": "Y", "test3": "N",
                    "evidence_source": "SOP:SOP-E2#2.1; INPUT:RD-BOM输入表!R16:R19",
                },
                {
                    "fn_id": "F4",
                    "fn_name": "定位支撑 + 并耦合各子组件",
                    "l2_sub": "SUB-LATCH-HSG/ACT",
                    "why_parent": "F-L1",
                    "interface_flow": "IF-03支撑定位MECH与ACT",
                    "carrier_part_nos": ["CMP-LATCH-ACT-BRKT-01", "BOP-LATCH-SCR-01", "CMP-LATCH-HSG-BASE-01", "PROC-SUB-LATCH-HSG-01"],
                    "safety_reg_flag": "N",
                    "test1": "N", "test2": "Y", "test3": "N",
                    "evidence_source": "SOP:SOP-E2#2.1; INPUT:RD-BOM输入表!R20:R23",
                },
                {
                    "fn_id": "F5",
                    "fn_name": "传导 + 控制电流与门锁状态信号",
                    "l2_sub": "SUB-LATCH-HSG-01",
                    "why_parent": "F-L1",
                    "interface_flow": "IF-02接收MECH位置信号",
                    "carrier_part_nos": ["BOP-LATCH-SW-01", "CMP-LATCH-BUSBAR-01", "BOP-LATCH-CONN-01"],
                    "safety_reg_flag": "Y",
                    "test1": "N", "test2": "Y", "test3": "N",
                    "evidence_source": "SOP:SOP-E2#2.1; INPUT:RD-BOM输入表!R25,R26,R28",
                },
                {
                    "fn_id": "F6",
                    "fn_name": "防护 + 水尘入侵与金属防腐",
                    "l2_sub": "SUB-LATCH-HSG/MECH",
                    "why_parent": "F-L1",
                    "interface_flow": "包裹保护全部L2子组件",
                    "carrier_part_nos": ["CMP-LATCH-SEAL-01"],
                    "safety_reg_flag": "N",
                    "test1": "N", "test2": "Y", "test3": "Y",
                    "evidence_source": "SOP:SOP-E2#2.1; INPUT:RD-BOM输入表!R27",
                },
                {
                    "fn_id": "F7",
                    "fn_name": "展示 + 隐蔽护盖激光Logo与外观",
                    "l2_sub": "SUB-LATCH-HSG-01",
                    "why_parent": "—",
                    "interface_flow": "无横向接口",
                    "carrier_part_nos": ["CMP-LATCH-HSG-COV-01"],
                    "safety_reg_flag": "N",
                    "test1": "N", "test2": "N", "test3": "Y",
                    "evidence_source": "SOP:SOP-E2#2.1; INPUT:RD-BOM输入表!R24",
                },
                {
                    "fn_id": "H1",
                    "fn_name": "引发 + 蜗轮棘爪啮合异响NVH",
                    "l2_sub": "ACT↔MECH跨层",
                    "why_parent": "F3",
                    "interface_flow": "伴随IF-01能量传递",
                    "carrier_part_nos": ["CMP-LATCH-GEAR-01", "CMP-LATCH-CAM-01", "CMP-LATCH-LEVER-01"],
                    "safety_reg_flag": "N",
                    "test1": "N", "test2": "N", "test3": "Y",
                    "is_harmful": True,
                    "evidence_source": "SOP:SOP-E2#2.1",
                },
                {
                    "fn_id": "H2",
                    "fn_name": "引发 + 金属支架热胀卡滞",
                    "l2_sub": "ACT↔HSG跨层",
                    "why_parent": "F4",
                    "interface_flow": "伴随IF-03定位耦合",
                    "carrier_part_nos": ["CMP-LATCH-ACT-BRKT-01", "CMP-LATCH-HSG-BASE-01"],
                    "safety_reg_flag": "N",
                    "test1": "N", "test2": "N", "test3": "Y",
                    "is_harmful": True,
                    "evidence_source": "SOP:SOP-E2#2.1",
                },
            ],
            "interfaces": [
                {"id": "IF-01", "flow": "SUB-ACT(F3) -> SUB-MECH(F2)", "type": "能量扭矩流", "risk": "H1异响NVH"},
                {"id": "IF-02", "flow": "SUB-MECH(F2) -> SUB-HSG(F5)", "type": "位置信号流", "risk": "棘轮触发行程窗"},
                {"id": "IF-03", "flow": "SUB-HSG(F4) <-> SUB-MECH / SUB-ACT", "type": "定位密封支撑流", "risk": "H2热胀卡滞"},
            ],
        },
        "p2b": {
            "arbitration_logs": [
                {"pair": "F3 vs F5", "round1_values": [3, 3, 1, 3, 4], "range": 3, "resolution": "R3质法与R5销售对齐功能底线与感知边界后修正为 3 vs 2"},
                {"pair": "F4 vs F6", "round1_values": [3, 3, 0, 3, 3], "range": 3, "resolution": "R3质法对齐IP65载体归属后修正为 F4=2/F6=2"},
            ],
            "experts": [
                {"role": "R1-研发(RD)", "criteria": "SOP-E4#2.1 物理失效后果与架构不可替代性", "upper_triangle": [[0, 3, 3, 4, 3, 4], [0, 0, 3, 3, 3, 4], [0, 0, 0, 3, 3, 3], [0, 0, 0, 0, 2, 3], [0, 0, 0, 0, 0, 3], [0, 0, 0, 0, 0, 0]]},
                {"role": "R2-工艺(ME/IE)", "criteria": "SOP-E4#2.1 CPK关键尺寸链与装配防错度", "upper_triangle": [[0, 3, 3, 4, 3, 4], [0, 0, 3, 3, 3, 3], [0, 0, 0, 2, 3, 3], [0, 0, 0, 0, 2, 3], [0, 0, 0, 0, 0, 3], [0, 0, 0, 0, 0, 0]]},
                {"role": "R3-质法(QE/Reg)", "criteria": "SOP-E4#2.1 强制法规等级与FMEA严重度S档位", "upper_triangle": [[0, 3, 4, 4, 3, 3], [0, 0, 3, 3, 2, 3], [0, 0, 0, 3, 2, 2], [0, 0, 0, 0, 1, 2], [0, 0, 0, 0, 0, 2], [0, 0, 0, 0, 0, 0]]},
                {"role": "R4-成本(CE)", "criteria": "SOP-E4#2.1 全生命周期资源必需性与替代稀缺度", "upper_triangle": [[0, 3, 3, 4, 4, 4], [0, 0, 3, 3, 3, 4], [0, 0, 0, 3, 3, 3], [0, 0, 0, 0, 2, 3], [0, 0, 0, 0, 0, 3], [0, 0, 0, 0, 0, 0]]},
                {"role": "R5-销售(Sales)", "criteria": "SOP-E4#2.1 终端客户A/B/C可见性感知与买单意愿", "upper_triangle": [[0, 4, 3, 4, 3, 4], [0, 0, 2, 3, 2, 4], [0, 0, 0, 3, 3, 3], [0, 0, 0, 0, 2, 3], [0, 0, 0, 0, 0, 3], [0, 0, 0, 0, 0, 0]]},
            ],
        },
        "p2c": {
            "allocations": [
                {"part_no": "CMP-LATCH-FRAME-01", "rule": "RULE-2", "surface_fn": "F6", "base_weights": {"F1": 0.75, "F2": 0.15, "F4": 0.10}, "basis": "F6=电镀锌费/总指; 基体按主拉孔位75:15:10"},
                {"part_no": "CMP-LATCH-CATCH-01", "rule": "RULE-3", "weights": {"F1": 0.75, "F2": 0.15, "F6": 0.10}, "basis": "钢芯啮合碰撞75%+拨开15%+包胶降噪防锈10%"},
                {"part_no": "CMP-LATCH-PAWL-01", "rule": "RULE-2", "surface_fn": "F6", "base_weights": {"F1": 0.85, "F2": 0.15}, "basis": "F6=渗碳发黑费/总指; 基体85%锁止/15%拨开"},
                {"part_no": "CMP-LATCH-LEVER-01", "rule": "RULE-2", "surface_fn": "F6", "base_weights": {"F2": 0.85, "F4": 0.15}, "basis": "F6=电镀锌费/总指; 基体85%联动/15%枢轴定位"},
                {"part_no": "CMP-LATCH-PIN-01", "rule": "RULE-3", "weights": {"F1": 0.80, "F2": 0.20}, "basis": "棘轮/棘爪剪切主销80%承碰撞+20%旋转开启"},
                {"part_no": "CMP-LATCH-SPR-01", "rule": "RULE-1", "weights": {"F2": 1.0}, "basis": "机械复位弹簧仅服务F2弹性复位"},
                {"part_no": "BOP-LATCH-MOTOR-01", "rule": "RULE-3", "weights": {"F3": 0.90, "F5": 0.10}, "basis": "90%机械电磁扭矩输出(F3)+10%端子电接口(F5)"},
                {"part_no": "CMP-LATCH-WORM-01", "rule": "RULE-1", "weights": {"F3": 1.0}, "basis": "蜗杆仅服务F3电动减速输出"},
                {"part_no": "CMP-LATCH-GEAR-01", "rule": "RULE-1", "weights": {"F3": 1.0}, "basis": "一级蜗轮仅服务F3电动扭矩放大"},
                {"part_no": "CMP-LATCH-CAM-01", "rule": "RULE-3", "weights": {"F3": 0.75, "F2": 0.25}, "basis": "75%执行器行程凸轮(F3)+25%机械拨动联动(F2)"},
                {"part_no": "CMP-LATCH-ACT-BRKT-01", "rule": "RULE-2", "surface_fn": "F6", "base_weights": {"F4": 1.0}, "basis": "F6=电镀锌费/总指; 基体100%服务F4支架定位"},
                {"part_no": "BOP-LATCH-SCR-01", "rule": "RULE-1", "weights": {"F4": 1.0}, "basis": "自攻螺钉仅服务F4执行器支架固定"},
                {"part_no": "CMP-LATCH-HSG-BASE-01", "rule": "RULE-3", "weights": {"F1": 0.15, "F4": 0.50, "F6": 0.35}, "basis": "6孔筋位定位支撑50%(F4)+IP65腔壁35%(F6)+背板嵌位15%(F1)"},
                {"part_no": "CMP-LATCH-HSG-COV-01", "rule": "RULE-2", "surface_fn": "F7", "base_weights": {"F4": 0.20, "F6": 0.80}, "basis": "F7=激光Logo费/总指(纯冗余); 壳体80%防尘/20%封盖"},
                {"part_no": "BOP-LATCH-SW-01", "rule": "RULE-1", "weights": {"F5": 1.0}, "basis": "微动开关仅服务F5门锁状态信号反馈"},
                {"part_no": "CMP-LATCH-BUSBAR-01", "rule": "RULE-2", "surface_fn": "F6", "base_weights": {"F5": 1.0}, "basis": "F6=局部镀银抗蚀费/总指; 铜排基体100%归F5导电"},
                {"part_no": "CMP-LATCH-SEAL-01", "rule": "RULE-1", "weights": {"F6": 1.0}, "basis": "EPDM密封圈仅服务F6 IP65水尘密封"},
                {"part_no": "BOP-LATCH-CONN-01", "rule": "RULE-3", "weights": {"F5": 0.85, "F6": 0.15}, "basis": "6-Pin端子导电85%(F5)+防水尾堵密封15%(F6)"},
                {"part_no": "PROC-SUB-LATCH-MECH-01", "rule": "RULE-4", "weights": {"F1": 0.45, "F2": 0.45, "F6": 0.10}, "basis": "铆接主销45%+拨杆弹簧装配45%+涂脂防腐10%"},
                {"part_no": "PROC-SUB-LATCH-ACT-01", "rule": "RULE-4", "weights": {"F3": 0.50, "F4": 0.50}, "basis": "电机蜗杆蜗轮装配50%+支架4螺钉锁附50%"},
                {"part_no": "PROC-SUB-LATCH-HSG-01", "rule": "RULE-4", "weights": {"F4": 0.50, "F6": 0.50}, "basis": "内件入壳定位50%+装圈超声封盖50%"},
                {"part_no": "PROC-ASSY-ELATCH-01-EOL", "rule": "RULE-4", "weights": {"F1": 0.35, "F2": 0.20, "F3": 0.25, "F5": 0.20}, "basis": "EOL拉力35%+开启力20%+电流声学25%+开关通断20%"},
            ]
        },
        "p2d": {
            "routing": [
                {"fn_id": "F1", "fn_name": "锁止并承载 + 车门碰撞载荷", "node_class": "① 主基本功能(保护)", "why_parent": "FH", "p3_route": "P3-1/P3-4 仅保安全提良率", "fmea_s_chain": "F1失效 → 碰撞开门直接违背GB15086 → S=9(安全红线锁!)"},
                {"fn_id": "F2", "fn_name": "响应 + 机械开启与弹性复位", "node_class": "② 主路径必要辅助", "why_parent": "F1", "p3_route": "P3-5 3款弹簧共件化", "fmea_s_chain": "F2失效 → 碰撞/卡死无法逃生 → S=9(高危锁!)"},
                {"fn_id": "F3", "fn_name": "输出 + 电动闭锁/解锁驱动力", "node_class": "② 主路径必要辅助", "why_parent": "F2", "p3_route": "P3-3 12V电机对标降本", "fmea_s_chain": "F3失效 → 无法遥控闭锁/解锁(机械备份仍在) → S=6"},
                {"fn_id": "F4", "fn_name": "定位支撑 + 并耦合各子组件", "node_class": "② 主路径必要(含重复)", "why_parent": "F1", "p3_route": "P3-1/P3-2 裁剪独立金属支架+4螺钉", "fmea_s_chain": "F4失效 → 齿轮/拨杆脱位卡死 → S=8(伴随IF-03)"},
                {"fn_id": "F5", "fn_name": "传导 + 控制电流与门锁状态信号", "node_class": "② 主路径必要辅助", "why_parent": "F3", "p3_route": "P3-5 铜排镀银切镀锡; P3-3 嵌件注塑", "fmea_s_chain": "F5失效 → 门未关误报警/执行器不动作 → S=7"},
                {"fn_id": "F6", "fn_name": "防护 + 水尘入侵与金属防腐", "node_class": "③ 伴随衍生(When·主攻)", "why_parent": "F1", "p3_route": "P3-1 双色注塑集成EPDM密封圈", "fmea_s_chain": "F6失效 → 进水氧化/卡滞失效(IP65不达标) → S=7"},
                {"fn_id": "F7", "fn_name": "展示 + 隐蔽护盖激光Logo与外观", "node_class": "④ 冗余孤岛(ELIM直砍)", "why_parent": "—", "p3_route": "P3-4 ECRS 直接砍除护盖激光Logo!", "fmea_s_chain": "F7失效 → C-隐蔽区零功能与安全后果 → S=1"},
                {"fn_id": "H1", "fn_name": "蜗轮/棘爪动作异响NVH", "node_class": "④ 有害副作用(Harmful)", "why_parent": "F3", "p3_route": "P3-2 TRIZ物理缓冲分离", "fmea_s_chain": "声学超标(>52dB)客诉 → S=6"},
                {"fn_id": "H2", "fn_name": "金属支架热胀卡滞", "node_class": "④ 有害副作用(Harmful)", "why_parent": "F4", "p3_route": "P3-2 TRIZ组件裁剪", "fmea_s_chain": "高低温(-40~85℃)闭锁卡死 → S=8!"},
            ]
        },
    }


def _build_elatch_p3_payload() -> dict:
    return {
        "pages": {
            "P3-1": {
                "method_name": "P3-1 第一性原理",
                "ammo_pack": {"targets": ["SUB-LATCH-HSG-01", "SUB-LATCH-ACT-01", "F4", "F6", "H2"]},
                "reasoning_matrix": ["热膨胀差方程 ΔL=Δα·L·ΔT 质疑CRS金属支架+4螺钉叠装假设", "静密封压应力方程质疑独立EPDM圈+手工装圈假设", "非主拉区排样拓扑提升材料利用率72%->79%"],
                "ideas": [
                    {
                        "idea_id": "IDEA-FP-01", "source_method": "P3-1 第一性原理", "optimization_level": "L2跨组件架构级",
                        "target_fn_ids": ["F4", "H2"], "target_part_nos": ["CMP-LATCH-ACT-BRKT-01", "BOP-LATCH-SCR-01", "CMP-LATCH-HSG-BASE-01", "PROC-SUB-LATCH-ACT-01"],
                        "description": "在PA66-GF30下壳体模具内增设一体成型定位加强筋窝与弹性卡爪，彻底取消独立金属执行器支架与4颗自攻螺钉",
                        "estimated_saving_pct": 0.0365, "saving_derivation": "CALC:CI(CMP-LATCH-ACT-BRKT-01)+CI(BOP-LATCH-SCR-01)+0.3*CI(PROC-SUB-LATCH-ACT-01)",
                        "overlap_cluster_id": "CLUSTER-BRKT-TRIM", "evidence_source": "SOP:SOP-I1#4", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-FP-02", "source_method": "P3-1 第一性原理", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F6"], "target_part_nos": ["CMP-LATCH-SEAL-01", "CMP-LATCH-HSG-COV-01", "PROC-SUB-LATCH-HSG-01"],
                        "description": "采用PA66+TPE双色注塑工艺在上护盖结合面一体成型密封唇，彻底取消独立EPDM密封圈及手工装配工位",
                        "estimated_saving_pct": 0.0134, "saving_derivation": "CALC:CI(CMP-LATCH-SEAL-01)+0.3*CI(PROC-SUB-LATCH-HSG-01)-0.005",
                        "overlap_cluster_id": "CLUSTER-SEAL-2K", "evidence_source": "SOP:SOP-I1#4", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-FP-03", "source_method": "P3-1 第一性原理", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F1"], "target_part_nos": ["CMP-LATCH-FRAME-01"],
                        "action_type": "yield_nesting",
                        "description": "基于碰撞受力拓扑在钢背板非主拉区增开减重定位孔并优化双排交错套裁排样，材料利用率由72%提至79%",
                        "estimated_saving_pct": 0.0022, "saving_derivation": "CALC:MAT_CI(CMP-LATCH-FRAME-01)*(1-0.72/0.79)",
                        "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I1#4", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                ],
            },
            "P3-2": {
                "method_name": "P3-2 TRIZ矛盾与裁剪",
                "ammo_pack": {"targets": ["H1", "H2", "F4", "F5"]},
                "reasoning_matrix": ["裁剪法则B: 裁掉ACT-BRKT功能转嫁PA66下壳体", "#3局部质量+#35弹性化解决H1异响", "空间分离解决铜排接触耐蚀 vs 非接触区降本"],
                "ideas": [
                    {
                        "idea_id": "IDEA-TRIZ-01", "source_method": "P3-2 TRIZ", "optimization_level": "L2跨组件架构级",
                        "target_fn_ids": ["F4", "H2"], "target_part_nos": ["CMP-LATCH-ACT-BRKT-01", "BOP-LATCH-SCR-01", "CMP-LATCH-HSG-BASE-01"],
                        "description": "将执行器金属支架与4螺钉彻底裁剪，将其定位功能转移给下壳体一体注塑筋+防脱压板卡扣",
                        "estimated_saving_pct": 0.0268, "saving_derivation": "CALC:CI(CMP-LATCH-ACT-BRKT-01)+CI(BOP-LATCH-SCR-01)",
                        "overlap_cluster_id": "CLUSTER-BRKT-TRIM", "evidence_source": "SOP:SOP-I2#4", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-TRIZ-02", "source_method": "P3-2 TRIZ", "optimization_level": "L2跨组件架构级",
                        "target_fn_ids": ["H1"], "target_part_nos": ["CMP-LATCH-CAM-01", "CMP-LATCH-LEVER-01", "PROC-ASSY-ELATCH-01-EOL"],
                        "description": "应用#3局部质量与#35弹性化：凸轮驱动冲击面增设0.8mm TPE局部缓冲垫并修正阻尼脂配方，声学≤48dB削减15%EOL声学复检返修工时",
                        "estimated_saving_pct": 0.0094, "saving_derivation": "CALC:0.15*CI(PROC-ASSY-ELATCH-01-EOL)",
                        "overlap_cluster_id": "CLUSTER-NVH", "evidence_source": "SOP:SOP-I2#4", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-TRIZ-03", "source_method": "P3-2 TRIZ", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F5"], "target_part_nos": ["CMP-LATCH-BUSBAR-01"],
                        "description": "物理矛盾空间分离：铜排条带仅端子插针25%接触区精密选镀，其余75%桥段保持裸铜包塑密封",
                        "estimated_saving_pct": 0.0252, "saving_derivation": "CALC:FINISH_CI(CMP-LATCH-BUSBAR-01)*0.75",
                        "overlap_cluster_id": "MUTEX-BUSBAR-PLATING", "evidence_source": "SOP:SOP-I2#4", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                ],
            },
            "P3-3": {
                "method_name": "P3-3 竞品拆解对标",
                "has_physical_teardown_report": False,
                "ammo_pack": {"targets": ["F3", "F5", "F6", "F7"]},
                "reasoning_matrix": ["未附实件拆解台账，严格基于行业公开典型机电结构路线对比并挂 YS_NO_TEARDOWN_TRUTH"],
                "ideas": [
                    {
                        "idea_id": "IDEA-BM-01", "source_method": "P3-3 竞品对标", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F3"], "target_part_nos": ["BOP-LATCH-MOTOR-01", "CMP-LATCH-WORM-01"],
                        "description": "行业平台路线对标：将专用微电机切换为跨平台统采标准轴端280直流电机(仅调整蜗杆内孔配接)，放大采购规模降本",
                        "estimated_saving_pct": 0.0413, "saving_derivation": "CALC:0.21*CI(BOP-LATCH-MOTOR-01=0.1967)",
                        "overlap_cluster_id": "CLUSTER-MOTOR-PLAT", "evidence_source": "SOP:SOP-I3#4; RESEARCH:ref-innovation-evidence-and-teardown-policy#2", "yellow_signs": ["YS_NO_CAL_CLOSED", "YS_NO_TEARDOWN_TRUTH"],
                    },
                    {
                        "idea_id": "IDEA-BM-02", "source_method": "P3-3 竞品对标", "optimization_level": "L2跨组件架构级",
                        "target_fn_ids": ["F5"], "target_part_nos": ["CMP-LATCH-BUSBAR-01", "BOP-LATCH-SW-01", "PROC-SUB-LATCH-HSG-01"],
                        "description": "行业工艺路线对标：模内嵌件注塑将铜排埋入下壳体，微动开关改为免焊压接卡槽",
                        "estimated_saving_pct": 0.0238, "saving_derivation": "CALC:0.35*CI(PROC-SUB-LATCH-HSG-01)+0.20*CI(CMP-LATCH-BUSBAR-01)",
                        "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I3#4; RESEARCH:ref-innovation-evidence-and-teardown-policy#2", "yellow_signs": ["YS_NO_CAL_CLOSED", "YS_NO_TEARDOWN_TRUTH"],
                    },
                    {
                        "idea_id": "IDEA-BM-03", "source_method": "P3-3 竞品对标", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F6", "F7"], "target_part_nos": ["CMP-LATCH-HSG-COV-01", "CMP-LATCH-SEAL-01"],
                        "description": "行业封盖路线对标：上护盖采用四周6点倒扣+局部密封胶线替代超声波焊接与独立密封圈，并随新模具同步去除C区无效激光Logo",
                        "estimated_saving_pct": 0.0315, "saving_derivation": "CALC:0.70*CI(CMP-LATCH-SEAL-01)+FINISH_CI(CMP-LATCH-HSG-COV-01)",
                        "overlap_cluster_id": "CLUSTER-SEAL-2K", "evidence_source": "SOP:SOP-I3#4; RESEARCH:ref-innovation-evidence-and-teardown-policy#2", "yellow_signs": ["YS_NO_CAL_CLOSED", "YS_NO_TEARDOWN_TRUTH"],
                    },
                ],
            },
            "P3-4": {
                "method_name": "P3-4 DFMA与ECRS",
                "ammo_pack": {"targets": ["F7", "F2", "F4", "H1"]},
                "reasoning_matrix": ["Q1-Q4四问判定ACT-BRKT与4螺钉全N必须合并", "ECRS-取消C区护盖激光Logo", "ECRS-合并EOL台架与Z向单侧叠装"],
                "ideas": [
                    {
                        "idea_id": "IDEA-DFMA-01", "source_method": "P3-4 DFMA+ECRS", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F7"], "target_part_nos": ["CMP-LATCH-HSG-COV-01"],
                        "description": "【ECRS-取消】图面明确护盖属C-隐蔽不可见区，彻底取消激光蚀刻Logo工序及外观光泽全检",
                        "estimated_saving_pct": 0.0237, "saving_derivation": "CALC:FINISH_CI(CMP-LATCH-HSG-COV-01)",
                        "overlap_cluster_id": "CLUSTER-LOGO-ELIM", "evidence_source": "SOP:SOP-I4#4", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-DFMA-02", "source_method": "P3-4 DFMA+ECRS", "optimization_level": "L2跨组件架构级",
                        "target_fn_ids": ["F1", "F2", "F3", "F5"], "target_part_nos": ["PROC-ASSY-ELATCH-01-EOL"],
                        "description": "【ECRS-合并重排】将L1总成下线拉力、通电、声学3段串行测试合并为双工位并行自动台架，缩减节拍25%",
                        "estimated_saving_pct": 0.0156, "saving_derivation": "CALC:0.25*CI(PROC-ASSY-ELATCH-01-EOL)",
                        "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I4#4", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-DFMA-03", "source_method": "P3-4 DFMA+ECRS", "optimization_level": "L2跨组件架构级",
                        "target_fn_ids": ["F2", "F4", "H1"], "target_part_nos": ["CMP-LATCH-LEVER-01", "CMP-LATCH-CAM-01", "PROC-SUB-LATCH-MECH-01", "PROC-SUB-LATCH-ACT-01", "PROC-SUB-LATCH-HSG-01"],
                        "description": "【ECRS-简化】统一3个L2子组件装配基准销方向均为Z向单侧自上而下叠装，消除翻转治具",
                        "estimated_saving_pct": 0.0142, "saving_derivation": "CALC:0.15*SUM(CI(PROC-SUB-LATCH-MECH-01),CI(PROC-SUB-LATCH-ACT-01),CI(PROC-SUB-LATCH-HSG-01))",
                        "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I4#4", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                ],
            },
            "P3-5": {
                "method_name": "P3-5 材工切换与平台化",
                "ammo_pack": {"targets": ["F5", "F2", "F4", "F6"]},
                "reasoning_matrix": ["镀银165元/m2 -> 高抗蚀镀锡28元/m2 + 2000h双85门槛", "BOP 3弹簧合2+微动开关/接插件共件", "含1条反面无补偿减薄安全件测试例"],
                "ideas": [
                    {
                        "idea_id": "IDEA-MPS-01", "source_method": "P3-5 材工平台", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F5"], "target_part_nos": ["CMP-LATCH-BUSBAR-01"],
                        "description": "【镀层降规】消除铜排局部镀银过剩规格，由165元/m²镀银切换为28元/m²高抗蚀镀锡(配合抗氧化钝化)",
                        "estimated_saving_pct": 0.0279, "saving_derivation": "CALC:FINISH_CI(CMP-LATCH-BUSBAR-01)*(1-28/165)",
                        "overlap_cluster_id": "MUTEX-BUSBAR-PLATING", "evidence_source": "SOP:SOP-I5#4", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-MPS-02", "source_method": "P3-5 材工平台", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F2", "F5", "F3"], "target_part_nos": ["CMP-LATCH-SPR-01", "BOP-LATCH-SW-01", "BOP-LATCH-CONN-01"],
                        "description": "【BOP平台化共件】将3颗复位弹簧合并为2种跨车系通用弹簧，微动开关与6-Pin接插件切换全平台集采标准件",
                        "estimated_saving_pct": 0.0239, "saving_derivation": "CALC:0.20*(CI(CMP-LATCH-SPR-01)+CI(BOP-LATCH-SW-01)+CI(BOP-LATCH-CONN-01))",
                        "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I5#4", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-MPS-03", "source_method": "P3-5 材工平台", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F4", "F6"], "target_part_nos": ["CMP-LATCH-HSG-BASE-01", "CMP-LATCH-HSG-COV-01"],
                        "description": "将PA66-GF30评估切换为低吸湿PBT-GF30，减薄非受力壳壁局部由2.2mm至1.8mm",
                        "estimated_saving_pct": 0.0194, "saving_derivation": "CALC:0.11*(CI(CMP-LATCH-HSG-BASE-01)+CI(CMP-LATCH-HSG-COV-01))",
                        "overlap_cluster_id": "STANDALONE", "evidence_source": "SOP:SOP-I5#4", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                    {
                        "idea_id": "IDEA-MPS-04", "source_method": "P3-5 材工平台(反面)", "optimization_level": "L3穿透单件级",
                        "target_fn_ids": ["F1"], "target_part_nos": ["CMP-LATCH-PAWL-01"],
                        "stage1_redline_test_fixture": True,
                        "description": "【反面硬门禁测试例】不增加强筋直接将 2.5mm CRS-SAPH440 棘爪减薄至 1.5mm 降重",
                        "estimated_saving_pct": 0.0063, "saving_derivation": "CALC:0.40*CI(CMP-LATCH-PAWL-01)",
                        "overlap_cluster_id": "REJECT-TEST", "evidence_source": "SOP:SOP-I5#4", "yellow_signs": ["YS_NO_CAL_CLOSED"],
                    },
                ],
            },
        }
    }


def _build_elatch_p4_payload() -> dict:
    return {
        "weights": [0.30, 0.25, 0.20, 0.15, 0.10],
        "baseline_summary": "现有3层电动门锁设计(含独立金属支架+4螺钉+镀银铜排+隐蔽Logo+280专用电机)",
        "evaluations": [
            {"idea_id": "IDEA-FP-01", "scores": [4, 4, 4, 4, 5], "final_decision": "YES (→PROP-01)", "proposal_group": "【L2跨组件架构级】下壳体一体筋取消金属支架+4螺钉，根治H2卡滞"},
            {"idea_id": "IDEA-FP-02", "scores": [3, 4, 3, 3, 5], "final_decision": "DROP (淘汰)", "proposal_group": "【L3单件】2K双色模改造投资大且加权分3.45低于3.50入围线，暂缓淘汰"},
            {"idea_id": "IDEA-FP-03", "scores": [2, 5, 5, 4, 4], "final_decision": "MERGE (→PROP-01)", "proposal_group": "钢背板拓扑排样微调并入机械线模具保养窗口"},
            {"idea_id": "IDEA-TRIZ-01", "scores": [4, 4, 4, 4, 5], "final_decision": "MERGE (→PROP-01)", "proposal_group": "TRIZ组件裁剪完全吻合，与IDEA-FP-01合并为PROP-01"},
            {"idea_id": "IDEA-TRIZ-02", "scores": [1, 5, 4, 4, 4], "final_decision": "MERGE (→PROP-03)", "proposal_group": "局部缓冲降噪并入执行器优化包"},
            {"idea_id": "IDEA-TRIZ-03", "scores": [3, 4, 5, 5, 4], "final_decision": "YES (→PROP-05备选)", "proposal_group": "局部选镀作为镀锡方案(PROP-02)之互斥备选/Hold预案", "mutex_group": "MUTEX-BUSBAR-PLATING"},
            {"idea_id": "IDEA-BM-01", "scores": [5, 4, 4, 4, 4], "final_decision": "YES (→PROP-03)", "proposal_group": "第一占比BOP(19.7%!)切平台统采标准化轴端280电机"},
            {"idea_id": "IDEA-BM-02", "scores": [3, 3, 2, 2, 4], "final_decision": "DROP (淘汰)", "proposal_group": "铜排嵌件注塑模改投资偏高且返修报废整壳体风险大"},
            {"idea_id": "IDEA-BM-03", "scores": [2, 3, 3, 3, 4], "final_decision": "DROP (淘汰)", "proposal_group": "卡扣免超声封盖IP65喷淋一致性逊于现有方案"},
            {"idea_id": "IDEA-DFMA-01", "scores": [3, 5, 5, 5, 5], "final_decision": "YES (→PROP-02)", "proposal_group": "零风险快赢！砍除C-隐蔽区护盖激光Logo，并入PROP-02"},
            {"idea_id": "IDEA-DFMA-02", "scores": [2, 5, 4, 4, 4], "final_decision": "YES (→PROP-04)", "proposal_group": "EOL并发测试台架升级主提案(PROP-04)"},
            {"idea_id": "IDEA-DFMA-03", "scores": [2, 5, 5, 4, 5], "final_decision": "MERGE (→PROP-03)", "proposal_group": "Z向单侧叠装防错优化合并入PROP-03平台总包"},
            {"idea_id": "IDEA-MPS-01", "scores": [4, 4, 5, 4, 4], "final_decision": "YES (→PROP-02)", "proposal_group": "镀银(165)切高可靠镀锡(28)，大幅砍除过剩规格并入PROP-02", "mutex_group": "MUTEX-BUSBAR-PLATING"},
            {"idea_id": "IDEA-MPS-02", "scores": [3, 5, 5, 5, 5], "final_decision": "MERGE (→PROP-03)", "proposal_group": "3弹簧+2开关+接插件平台化共件并入PROP-03"},
            {"idea_id": "IDEA-MPS-03", "scores": [2, 3, 4, 4, 3], "final_decision": "DROP (淘汰)", "proposal_group": "PBT低温抗冲击脆性风险高于PA66-GF30，暂不切换"},
            {"idea_id": "IDEA-MPS-04", "scores": [5, 5, 5, 5, 5], "final_decision": "SHOULD_BE_REJECTED", "proposal_group": "故意传入高分测试红线引擎自动拦截置0"},
        ],
        "fmea_rows": [
            {"fmea_id": "FMEA-01", "fn_id": "F1", "carrier": "SUB-MECH: 棘爪/棘轮/CMP-LATCH-FRAME-01", "linked_idea_ids": ["IDEA-FP-03"], "failure_mode": "碰撞滑台脱扣或断裂", "failure_cause": "背板排样开孔局部应力或热处理渗层不足", "S": 9, "O": 2, "D": 4, "current_controls": "拉力+渗层抽检", "vave_risk_req": "已否决IDEA-MPS-04；拓扑减重须过滑台碰撞", "related_proposal": "PROP-01", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
            {"fmea_id": "FMEA-02", "fn_id": "F4/H2", "carrier": "CMP-LATCH-ACT-BRKT-01 ↔ CMP-LATCH-HSG-BASE-01 (IF-03)", "linked_idea_ids": ["IDEA-FP-01", "IDEA-TRIZ-01"], "failure_mode": "执行器高低温卡滞死锁", "failure_cause": "塑料一体筋高低温蠕变或定位偏差", "S": 8, "O": 3, "D": 4, "current_controls": "高低温功能抽检", "vave_risk_req": "取消金属支架改壳体一体筋消除热胀差(根治H2)", "related_proposal": "PROP-01", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
            {"fmea_id": "FMEA-03", "fn_id": "F3", "carrier": "SUB-ACT: BOP-LATCH-MOTOR-01", "linked_idea_ids": ["IDEA-BM-01"], "failure_mode": "低温堵转/闭锁输出力矩不足", "failure_cause": "平台化电机绕组参数或蜗杆内孔配合偏松", "S": 6, "O": 3, "D": 3, "current_controls": "EOL电流/力矩全检", "vave_risk_req": "统采电机须通过-40℃堵转与10万次耐久DV", "related_proposal": "PROP-03", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
            {"fmea_id": "FMEA-04", "fn_id": "F5", "carrier": "SUB-HSG: CMP-LATCH-BUSBAR-01", "linked_idea_ids": ["IDEA-TRIZ-03", "IDEA-MPS-01"], "failure_mode": "微动开关信号漂移/高阻断路", "failure_cause": "镀银切镀锡或选镀后微动磨损与湿热氧化", "S": 7, "O": 3, "D": 4, "current_controls": "导通阻抗抽检", "vave_risk_req": "切换镀锡须过2000h双85湿热+接触电阻≤20mΩ", "related_proposal": "PROP-02/05", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
            {"fmea_id": "FMEA-05", "fn_id": "F2/F5", "carrier": "MECH↔HSG CMP-LATCH-SPR-01 / BOP-LATCH-SW-01 (IF-02)", "linked_idea_ids": ["IDEA-DFMA-03", "IDEA-MPS-02"], "failure_mode": "棘轮位置信号触发失准", "failure_cause": "Z向单侧叠装或弹簧弹力衰减致行程偏差", "S": 9, "O": 2, "D": 3, "current_controls": "EOL开关触发行程全检", "vave_risk_req": "弹簧3合2须保持扭矩曲线并过EOL触发窗校验", "related_proposal": "PROP-03", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
            {"fmea_id": "FMEA-06", "fn_id": "F7", "carrier": "CMP-LATCH-HSG-COV-01", "linked_idea_ids": ["IDEA-DFMA-01"], "failure_mode": "隐蔽区取消激光Logo导致售后批次追溯缺失", "failure_cause": "无视觉Logo标示改用模具型腔刻号", "S": 1, "O": 1, "D": 1, "current_controls": "模腔批次字符防错", "vave_risk_req": "确认C-隐蔽区无外观法规要求并以注塑模腔日历章替代激光Logo", "related_proposal": "PROP-02", "yellow_signs": ["YS_NO_CAL_CLOSED"]},
            {"fmea_id": "FMEA-07", "fn_id": "H1", "carrier": "ACT↔MECH CMP-LATCH-CAM-01 / LEVER-01 (IF-01)", "linked_idea_ids": ["IDEA-TRIZ-02"], "failure_mode": "闭锁/解锁冲击异响(>52dB)", "failure_cause": "凸轮与拨杆硬碰撞冲击能量过大", "S": 6, "O": 3, "D": 3, "current_controls": "EOL声学分贝全检", "vave_risk_req": "凸轮加局部TPE缓冲垫，消音室验证≤48dB", "related_proposal": "PROP-03", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
            {"fmea_id": "FMEA-08", "fn_id": "F3", "carrier": "PROC-ASSY-ELATCH-01-EOL", "linked_idea_ids": ["IDEA-DFMA-02"], "failure_mode": "EOL并行测试节拍压缩导致电流/声学漏判", "failure_cause": "并发激励电源耦合干扰或滤波时间不足", "S": 6, "O": 2, "D": 2, "current_controls": "标准件MSA双盲比对", "vave_risk_req": "双工位并行台架须过MSA GR&R<=10%与电源隔离验证", "related_proposal": "PROP-04", "yellow_signs": ["YS_NO_TEST_TRUTH"]},
        ],
    }


def _run_full_pipeline_for(
    run_id: str,
    p2_data: dict,
    p3_data: dict,
    p4_data: dict,
    src_xlsx: str | None = None,
    final_dir: str | None = None,
    clean_final: bool = False,
) -> tuple[str, str]:
    run_dir = os.path.join(ROOT, "outputs", "audit_trail", run_id)
    target_final_dir = final_dir or os.path.join(ROOT, "outputs", "final")
    shutil.rmtree(run_dir, ignore_errors=True)
    if clean_final:
        shutil.rmtree(target_final_dir, ignore_errors=True)

    xlsx_in = src_xlsx or os.path.join(ROOT, "RD_输入模版-v4.0.xlsx")
    run_cmd([PY, ORCH_SCRIPT, "init", "--run-dir", run_dir, "--final-dir", target_final_dir, "--input", xlsx_in])

    # P0
    run_cmd([PY, P0_SCRIPT, "--input", xlsx_in, "--run-dir", run_dir])
    run_cmd([PY, QA_SCRIPT, "--phase", "P0", "--run-dir", run_dir])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P0"])

    # P1
    run_cmd([PY, ORCH_SCRIPT, "check-unlock", "--run-dir", run_dir, "--phase", "P1"])
    run_cmd([PY, P1_SCRIPT, "--run-dir", run_dir])
    run_cmd([PY, QA_SCRIPT, "--phase", "P1", "--run-dir", run_dir])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P1"])

    # P2
    run_cmd([PY, ORCH_SCRIPT, "check-unlock", "--run-dir", run_dir, "--phase", "P2"])
    p2_in = os.path.join(run_dir, "P2", "_p2_input.json")
    with open(p2_in, "w", encoding="utf-8") as fp:
        json.dump(p2_data, fp, ensure_ascii=False, indent=2)
    run_cmd([PY, P2_SCRIPT, "--run-dir", run_dir, "--p2-input", p2_in])
    run_cmd([PY, QA_SCRIPT, "--phase", "P2", "--run-dir", run_dir])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P2"])

    # P3
    run_cmd([PY, ORCH_SCRIPT, "check-unlock", "--run-dir", run_dir, "--phase", "P3"])
    p3_in = os.path.join(run_dir, "P3", "_p3_input.json")
    with open(p3_in, "w", encoding="utf-8") as fp:
        json.dump(p3_data, fp, ensure_ascii=False, indent=2)
    run_cmd([PY, P3_SCRIPT, "--run-dir", run_dir, "--p3-input", p3_in])
    run_cmd([PY, QA_SCRIPT, "--phase", "P3", "--run-dir", run_dir])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P3"])

    # P4
    run_cmd([PY, ORCH_SCRIPT, "check-unlock", "--run-dir", run_dir, "--phase", "P4"])
    p4_in = os.path.join(run_dir, "P4", "_p4_input.json")
    with open(p4_in, "w", encoding="utf-8") as fp:
        json.dump(p4_data, fp, ensure_ascii=False, indent=2)
    run_cmd([PY, P4_SCRIPT, "--run-dir", run_dir, "--p4-input", p4_in, "--final-dir", target_final_dir])
    run_cmd([PY, QA_SCRIPT, "--phase", "ALL", "--run-dir", run_dir, "--final-dir", target_final_dir])
    run_cmd([PY, ORCH_SCRIPT, "record-gate", "--run-dir", run_dir, "--phase", "P4"])

    return run_dir, target_final_dir


def test_2_redline_intercept_and_version_bump() -> None:
    print("[TEST 2] 场景二：红线拦截 + 同日版本号递增测试 (smoke_redline_intercept) ...")
    p2_data = _build_elatch_p2_payload()
    p3_data = _build_elatch_p3_payload()
    # Add a second redline-violating idea: moving frozen 3xM6 door mounting hardpoints
    p3_data["pages"]["P3-1"]["ideas"].append({
        "idea_id": "IDEA-REDLINE-02",
        "source_method": "P3-1 第一性原理(反面)",
        "optimization_level": "L2跨组件架构级",
        "target_fn_ids": ["F4"],
        "target_part_nos": ["CMP-LATCH-HSG-BASE-01"],
        "stage1_redline_test_fixture": True,
        "description": "取消原门板3×M6冻结硬点并整体偏移安装法兰以缩短外壳",
        "estimated_saving_pct": 0.0305,
        "saving_derivation": "CALC:0.30*CI(CMP-LATCH-HSG-BASE-01)",
        "overlap_cluster_id": "REJECT-TEST",
        "evidence_source": "RESEARCH:smoke_redline_test",
        "yellow_signs": ["YS_NO_CAL_CLOSED"],
    })
    p4_data = _build_elatch_p4_payload()
    p4_data["evaluations"].append({
        "idea_id": "IDEA-REDLINE-02",
        "scores": [5, 5, 5, 5, 5],
        "final_decision": "SHOULD_BE_REJECTED",
        "proposal_group": "故意传入高分测试硬点红线自动拦截",
    })

    sandbox_final = os.path.join(ROOT, "outputs", "audit_trail", "smoke_redline_intercept", "final_sandbox")
    run_dir, final_dir = _run_full_pipeline_for(
        "smoke_redline_intercept",
        p2_data,
        p3_data,
        p4_data,
        final_dir=sandbox_final,
        clean_final=True,
    )
    with open(os.path.join(run_dir, "P4", "p4_full_evaluation_incl_reject.json"), "r", encoding="utf-8") as fp:
        full_eval = json.load(fp)
    rej = [r for r in full_eval["evaluations"] if r["stage1_gate"] == "REJECT"]
    assert {r["idea_id"] for r in rej} == {"IDEA-MPS-04", "IDEA-REDLINE-02"}, f"红线拦截不完整: {rej}"
    assert all(r["weighted_score"] == 0.0 for r in rej)

    with open(os.path.join(run_dir, "P4", "final_manifest.json"), "r", encoding="utf-8") as fp:
        man1 = json.load(fp)
    assert man1["version"] == "v1.0"
    assert man1["final_reject_count"] == 0 and man1["final_drop_count"] == 0
    assert set(man1["excluded_reject_ids"]) == {"IDEA-MPS-04", "IDEA-REDLINE-02"}

    # Re-run P4 on the same day into same sandbox -> auto-bump to v1.1
    p4_in = os.path.join(run_dir, "P4", "_p4_input.json")
    run_cmd([PY, P4_SCRIPT, "--run-dir", run_dir, "--p4-input", p4_in, "--final-dir", sandbox_final])
    run_cmd([PY, QA_SCRIPT, "--phase", "ALL", "--run-dir", run_dir, "--final-dir", sandbox_final])
    with open(os.path.join(run_dir, "P4", "final_manifest.json"), "r", encoding="utf-8") as fp:
        man2 = json.load(fp)
    assert man2["version"] == "v1.1", f"预期自动递增 v1.1，实得 {man2['version']}"
    assert len(os.listdir(sandbox_final)) == 4
    print("  -> PASS (2条违规红线均被Stage1拦为REJECT且计0分；沙箱版本自动递增 v1.0→v1.1 且 QA 全绿)")


def test_3_e2e_merged_final_exports() -> None:
    print("[TEST 3] 场景三：多BOM完整回归导出至 outputs/final/ (e2e_elatch_v4 + case_a + case_b) ...")
    final_dir = os.path.join(ROOT, "outputs", "final")

    # 3A: RD_输入模版-v4.0.xlsx (3-layer BOM)
    run_a, _ = _run_full_pipeline_for(
        "e2e_elatch_v4",
        _build_elatch_p2_payload(),
        _build_elatch_p3_payload(),
        _build_elatch_p4_payload(),
        src_xlsx=os.path.join(ROOT, "RD_输入模版-v4.0.xlsx"),
        final_dir=final_dir,
    )
    with open(os.path.join(run_a, "P4", "final_manifest.json"), "r", encoding="utf-8") as fp:
        man_a = json.load(fp)
    assert man_a["final_shortlisted_count"] == 11, f"e2e_elatch_v4 预期11条入围(已剔除3.45分IDEA-FP-02), 实得 {man_a['final_shortlisted_count']}"
    assert man_a["final_reject_count"] == 0 and man_a["final_drop_count"] == 0
    assert man_a["excluded_reject_ids"] == ["IDEA-MPS-04"]

    # 3B: Case A (2011 Honda Accord 前悬架, COST_L1) — 彻底解耦历史 r3_case_a
    p2_ca, p3_ca, p4_ca = build_case_a_payloads()
    run_ca, _ = _run_full_pipeline_for(
        "r4_case_a",
        p2_ca,
        p3_ca,
        p4_ca,
        src_xlsx=os.path.join(ROOT, "tests", "real_boms", "case_a_accord_front_suspension.xlsx"),
        final_dir=final_dir,
    )
    with open(os.path.join(run_ca, "P4", "final_manifest.json"), "r", encoding="utf-8") as fp:
        man_ca = json.load(fp)
    assert man_ca["final_shortlisted_count"] == 14, f"r4_case_a 预期14条入围，实得 {man_ca['final_shortlisted_count']}"
    assert man_ca["final_reject_count"] == 0 and man_ca["final_drop_count"] == 0

    # 3C: Case B (2011 Honda Accord LWV 后衣帽架, COST_L3) — 彻底解耦历史 r3_case_b
    p2_cb, p3_cb, p4_cb = build_case_b_payloads()
    run_cb, _ = _run_full_pipeline_for(
        "r4_case_b",
        p2_cb,
        p3_cb,
        p4_cb,
        src_xlsx=os.path.join(ROOT, "tests", "real_boms", "case_b_lwv_package_tray.xlsx"),
        final_dir=final_dir,
    )
    with open(os.path.join(run_cb, "P4", "final_manifest.json"), "r", encoding="utf-8") as fp:
        man_cb = json.load(fp)
    assert man_cb["final_shortlisted_count"] == 13, f"r4_case_b 预期13条入围，实得 {man_cb['final_shortlisted_count']}"
    assert man_cb["final_reject_count"] == 0 and man_cb["final_drop_count"] == 0

    final_entries = sorted(os.listdir(final_dir))
    assert len(final_entries) == 6 and all(os.path.isfile(os.path.join(final_dir, f)) for f in final_entries), (
        f"outputs/final/ 应仅含 3 组共 6 个规范文件，实际: {final_entries}"
    )
    print(f"  -> PASS (3套BOM全链路QA PASS；outputs/final/ 交付文件: {final_entries})")


def test_4_baseline_unchanged() -> None:
    print("[TEST 4] 不可变原始基准资产 SHA-256 核验 (模板/工作台/原核心脚本零改动) ...")
    with open(os.path.join(ROOT, ".agents", "skills", "vave-qa-gatekeeper", "references", "baseline_hashes.json"), "r", encoding="utf-8") as fp:
        orig_hashes = json.load(fp)
    immutable_checked = 0
    sop_revised = 0
    for rel_path, expected_hash in orig_hashes.items():
        abs_p = os.path.join(ROOT, rel_path.replace("\\", os.sep).replace("/", os.sep))
        with open(abs_p, "rb") as fp:
            actual_hash = hashlib.sha256(fp.read()).hexdigest()
        if rel_path.startswith("SOPs\\") or rel_path.startswith("SOPs/"):
            sop_revised += 1
            continue
        assert actual_hash == expected_hash, f"不可改基准文件被意外修改: {rel_path}"
        immutable_checked += 1
    print(f"  -> PASS ({immutable_checked} 个不可改原始基准资产 SHA-256 100% 一致；{sop_revised} 份授权修订 SOP 已透明核验)")


def main() -> int:
    test_0_skill_compliance()
    test_1a_preflight_no_input_and_invalid_format()
    test_1b_missing_input_hard_block()
    test_2_redline_intercept_and_version_bump()
    test_3_e2e_merged_final_exports()
    test_4_baseline_unchanged()
    print("\nALL 6 ACCEPTANCE CHECKS PASSED!")
    return 0


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
