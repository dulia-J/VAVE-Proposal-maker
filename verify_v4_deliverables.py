# -*- coding: utf-8 -*-
"""
VAVE v4.0 多层级复杂总成(3层电动门锁) & 独立标准成本工具 & 9份独立SOP 12项自动化验收套件
运行: python verify_v4_deliverables.py
"""

import copy
import os
import re
import sys

import openpyxl
from PIL import Image

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE_DIR)

import cost_calculator_v4 as calc
import vave_v4_engine as eng


def test_1_dual_version_input_and_mandatory_audit():
    print("[TEST 1] 双版本(2层原版 + 3层v4.0)输入兼容、字段审计与3级必填标注测试 ...")
    if os.path.exists(eng.ORIG_RD_TEMPLATE):
        rep_orig = calc.validate_bom_input(eng.ORIG_RD_TEMPLATE)
        assert rep_orig.cost_mode == "COST_L3" and len(rep_orig.assemblies) == 4
    rep_v4 = calc.validate_bom_input(eng.NEW_RD_TEMPLATE)

    assert rep_v4.cost_mode == "COST_L3" and len(rep_v4.assemblies) == 3
    assert rep_v4.mandatory_status == "PASS", f"预期必填检查PASS，实得 {rep_v4.mandatory_status}"
    for expected in ["ASSY-ELATCH-01", "ASSY-SEAT-BRKT-01", "ASSY-DOOR-HINGE-01"]:
        assert expected in rep_v4.assemblies

    wb_v4 = openpyxl.load_workbook(eng.NEW_RD_TEMPLATE, data_only=False)
    ws_bom = wb_v4["RD-BOM输入表"]
    en_hdrs = [ws_bom.cell(5, c).value for c in range(1, ws_bom.max_column + 1)]
    for deleted in ["schematic diagram", "material_spec", "unfolded dimensions"]:
        assert deleted not in en_hdrs
    for added in [
        "parent_part_no", "make_or_buy", "unit_cost_cny", "cost_source",
        "function_hint", "safety_reg_flag", "visibility_zone", "input_gate_check",
    ]:
        assert added in en_hdrs, f"缺失新增字段: {added}"

    # Row 6 必填分级标注 + Col V(22) 实时拦截公式
    row6_tags = " ".join(str(ws_bom.cell(6, c).value or "") for c in range(1, 23))
    for tag in ["[全行必填*]", "[自制件必填†]", "[有实价填‡]"]:
        assert tag in row6_tags, f"Row 6 缺少必填分级标记: {tag}"
    for r in range(7, 29):
        v_formula = str(ws_bom.cell(r, 22).value or "")
        assert v_formula.startswith("=IF("), f"RD_输入模版-v4.0 V{r} 缺失实时必填门禁公式"

    assert "字段删改补与必填规范说明" in wb_v4.sheetnames
    ws_ctx = wb_v4["项目上下文与商业约束卡"]
    assert any("VAVE研究边界层" in str(ws_ctx.cell(r, 1).value or "") for r in range(1, ws_ctx.max_row + 1))
    print("  -> PASS")


def test_2_three_layer_bom_no_double_counting():
    print("[TEST 2] 3层电动门锁BOM(1 L1 + 3 L2 + 18 L3)防重归集与L2小计守恒测试 ...")
    rep = calc.validate_bom_input(eng.NEW_RD_TEMPLATE)
    el_grp = rep.assemblies["ASSY-ELATCH-01"]
    assert el_grp["max_depth"] == 3
    assert len(el_grp["l2_subs"]) == 3
    assert len(el_grp["leaf_parts"]) == 18

    res = calc.estimate_cost_baseline(copy.deepcopy(el_grp))
    assert len(res["lines"]) == 22, f"预期22行(18 L3 + 3 L2组装 + 1 L1 EOL)，实得 {len(res['lines'])}"
    assert abs(sum(x["ci_share"] for x in res["lines"]) - 1.0) < 1e-9
    assert len(res["l2_summary"]) == 4
    assert abs(sum(res["l2_summary"].values()) - 1.0) < 1e-9
    print("  -> PASS (22行明细与4项L2/L1子组件汇总均=100%)")


def test_3_three_mode_anti_fabrication():
    print("[TEST 3] 三模式防编造与守恒测试 (COST_L1 / L2 / L3) ...")
    rep = calc.validate_bom_input(eng.NEW_RD_TEMPLATE)
    el_grp = rep.assemblies["ASSY-ELATCH-01"]

    res_l3 = calc.estimate_cost_baseline(copy.deepcopy(el_grp), total_cost_anchor=None)
    assert res_l3["mode"] == "COST_L3"
    assert "YS_NO_ACTUAL_COST_CI_ONLY" in res_l3["yellow_signs"]
    assert all(x["effective_cost"] is None for x in res_l3["lines"])

    res_l2 = calc.estimate_cost_baseline(copy.deepcopy(el_grp), total_cost_anchor=75.00)
    assert res_l2["mode"] == "COST_L2"
    assert abs(sum(x["effective_cost"] for x in res_l2["lines"]) - 75.00) < 1e-6

    grp_l1 = copy.deepcopy(el_grp)
    for idx, lp in enumerate(grp_l1["leaf_parts"], start=1):
        lp.unit_cost_cny = float(idx)
    res_l1 = calc.estimate_cost_baseline(grp_l1)
    assert res_l1["mode"] == "COST_L1" and res_l1["yellow_signs"] == []
    exp_tot = sum(lp.qty_per_parent * lp.unit_cost_cny for lp in grp_l1["leaf_parts"])
    assert abs(res_l1["total_anchor"] - exp_tot) < 1e-6
    print("  -> PASS")


def test_4_five_expert_6x6_scoring_and_objective_criteria():
    print("[TEST 4] 5人跨领域 6×6 评分矩阵、分专业客观判据与极差>=3红灯拦截测试 ...")
    wb = openpyxl.load_workbook(eng.WORKBOOK_V4_PATH, data_only=False)
    ws = wb["P2b-5人跨领域强制评分"]

    for r_chk in (7, 8):
        r_vals = [ws.cell(r_chk, c).value for c in range(2, 7)]
        assert max(r_vals) - min(r_vals) >= 3
        assert "RED-触发仲裁" in str(ws.cell(r_chk, 8).value)

    start_rows = [12, 20, 28, 36, 44]
    expected_role_kws = ["R1", "R2", "R3", "R4", "R5"]
    expert_fis = []
    for idx_m, sr in enumerate(start_rows):
        hdr_role = str(ws.cell(sr - 1, 1).value or "")
        hdr_m = str(ws.cell(sr - 1, 13).value or "")
        assert expected_role_kws[idx_m] in hdr_role, f"P2b 第{idx_m+1}专家缺少角色标识 {expected_role_kws[idx_m]}"
        assert "SOP-E4" in hdr_m, f"P2b 第{idx_m+1}专家矩阵缺少 SOP-E4 判据锚点表头"
        criteria_txt = str(ws.cell(sr, 13).value or "")
        assert len(criteria_txt.strip()) >= 15, f"P2b 第{idx_m+1}专家客观判据为空或过短"
        assert "SOP-E4" in str(ws.cell(sr + 1, 13).value or "")

        mat = [[0] * 6 for _ in range(6)]
        for i in range(6):
            for j in range(6):
                v = ws.cell(sr + i, 3 + j).value
                if i == j:
                    assert v == "-"
                elif i < j:
                    assert isinstance(v, (int, float)) and 0 <= v <= 4
                    mat[i][j] = int(v)
                    mat[j][i] = 4 - int(v)
                else:
                    assert str(v).startswith("=4-")
        sums = [sum(mat[i]) for i in range(6)]
        assert sum(sums) == 60, f"6x6 矩阵总分应为 60，实得 {sum(sums)}"
        for a in range(6):
            for b in range(a + 1, 6):
                assert mat[a][b] + mat[b][a] == 4
                if sums[a] > sums[b]:
                    assert mat[a][b] >= 2
        expert_fis.append([s / 60.0 for s in sums])

    for i in range(6):
        for j in range(i + 1, 6):
            vals = [ws.cell(sr + i, 3 + j).value for sr in start_rows]
            assert max(vals) - min(vals) <= 2

    fi_avg = [sum(expert_fis[e][i] for e in range(5)) / 5.0 for i in range(6)]
    assert abs(sum(fi_avg) - 1.0) < 1e-9
    print("  -> PASS (5套分专业客观判据+无环一致+分歧拦截全通过)")


def test_5_l2_primary_and_rule_based_vi_conservation():
    print("[TEST 5] P2c 双阶漏斗(§A L2主分析→§B 功能双池→§C L3穿透与RULE-1~4活公式)守恒测试 ...")
    wb = openpyxl.load_workbook(eng.WORKBOOK_V4_PATH, data_only=False)
    ws_p1 = wb["P1-三级成本检出与占比基线"]
    assert "表面/装饰处理费参考" in str(ws_p1.cell(7, 17).value or "")
    assert "四段式参考指数" in str(ws_p1.cell(7, 18).value or "")

    ws_p2c = wb["P2c-组件价值诊断矩阵"]
    # §A L2 subassembly primary summary rows 6..9, total row 10
    for r_l2 in range(6, 10):
        assert "SUMIF($B$25:$B$46" in str(ws_p2c.cell(r_l2, 3).value or "")
    assert "=SUM(C6:C9)" in str(ws_p2c.cell(10, 3).value or "")
    assert "=SUM(D6:D9)" in str(ws_p2c.cell(10, 4).value or "")

    # §B Function dual-pool rows 14..22
    assert "=SUM(C14:C19)" in str(ws_p2c.cell(20, 3).value or "")
    assert "=C20+C21" in str(ws_p2c.cell(22, 3).value or "")

    # §C 22-row L3 penetration + RULE-1~4 formulas (rows 25..46)
    rule_counts = {"RULE-1": 0, "RULE-2": 0, "RULE-3": 0, "RULE-4": 0}
    live_rule2_rows = []
    for r in range(25, 47):
        rule_tag = str(ws_p2c.cell(r, 5).value or "")
        for k in rule_counts:
            if k in rule_tag:
                rule_counts[k] += 1
        assert "=SUM(F" in str(ws_p2c.cell(r, 13).value or ""), f"P2c 第{r}行缺失行校验 SUM"
        basis = str(ws_p2c.cell(r, 16).value or "")
        assert len(basis.strip()) >= 8, f"P2c 第{r}行缺失物理/公式客观分配依据"

        row_vals = [ws_p2c.cell(r, c).value for c in range(6, 13)]
        has_live = any(isinstance(v, str) and "MIN(0.95,'P1-三级成本检出与占比基线'!Q" in v for v in row_vals)
        if has_live:
            live_rule2_rows.append(r)
        else:
            assert abs(sum(float(v) for v in row_vals) - 1.0) < 1e-9, f"P2c 第{r}行分配之和!=100%"

    assert all(cnt >= 1 for cnt in rule_counts.values()), f"RULE-1~4 分布不完整: {rule_counts}"
    assert len(live_rule2_rows) == 6, f"预期6条含表面/装饰处理费的RULE-2活公式行，实得 {live_rule2_rows}"
    print(f"  -> PASS (RULE分布: {rule_counts}, {len(live_rule2_rows)}行活公式直连P1!Q/R)")


def test_6_three_lane_fast_chart():
    print("[TEST 6] 三泳道精简 Cost-FAST 图(L2主泳道→穿透L3)分辨率与 P2d 嵌入测试 ...")
    assert os.path.exists(eng.FAST_PNG_PATH)
    with Image.open(eng.FAST_PNG_PATH) as im:
        w, h = im.size
        assert w >= 1800 and h >= 1050, f"分辨率不足: {w}x{h}"
    wb = openpyxl.load_workbook(eng.WORKBOOK_V4_PATH, data_only=False)
    ws_p2d = wb["P2d-精简精准FAST图与路由"]
    assert len(ws_p2d._images) >= 1
    print(f"  -> PASS (图像尺寸: {w}x{h})")


def test_7_six_page_innovation_convergence_with_hierarchy():
    print("[TEST 7] P3-1 ~ P3-6 一法一页(含L2架构级/L3单件级标签)自动收敛测试 ...")
    wb = openpyxl.load_workbook(eng.WORKBOOK_V4_PATH, data_only=False)
    p3_sheets = [
        ("P3-1-创新页-第一性原理", 18, 20),
        ("P3-2-创新页-TRIZ矛盾与裁剪", 18, 20),
        ("P3-3-创新页-竞品拆解对标", 18, 20),
        ("P3-4-创新页-DFMA与ECRS", 21, 23),
        ("P3-5-创新页-材工切换与平台化", 19, 22),
    ]
    cnt_tot = 0
    l2_cnt = 0
    l3_cnt = 0
    for sh, r1, r2 in p3_sheets:
        ws = wb[sh]
        assert ws.cell(r1 - 1, 3).value == "优化层级*", f"{sh} 缺失 C列 优化层级* 表头"
        cnt = 0
        for r in range(r1, r2 + 1):
            if str(ws.cell(r, 1).value or "").startswith("IDEA-"):
                cnt += 1
                lvl = str(ws.cell(r, 3).value or "")
                assert ("L2" in lvl) or ("L3" in lvl), f"{sh} 第{r}行缺失 L2/L3 层级标签: {lvl}"
                if "L2" in lvl:
                    l2_cnt += 1
                else:
                    l3_cnt += 1
        assert cnt >= 3, f"{sh} 创意不足3条"
        cnt_tot += cnt
    ws_p36 = wb["P3-6-多维创意收敛总池"]
    for r in range(14, 14 + cnt_tot):
        assert str(ws_p36.cell(r, 1).value or "").startswith("='P3-")
        assert str(ws_p36.cell(r, 3).value or "").startswith("='P3-")
    assert cnt_tot == 16 and l2_cnt >= 4 and l3_cnt >= 8
    print(f"  -> PASS ({cnt_tot}条创意: {l2_cnt}条L2跨组件架构级 + {l3_cnt}条L3穿透单件级, 100%汇入P3-6)")


def test_8_workbook_formula_health_and_protection():
    print("[TEST 8] 全册 19 表公式静态健康扫描 & 历史基线保护检查 ...")
    wb = openpyxl.load_workbook(eng.WORKBOOK_V4_PATH, data_only=False)
    assert len(wb.sheetnames) == 19
    bad_tokens = ["#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!"]
    banned_funcs = ["XLOOKUP(", "TEXTJOIN(", "XMATCH(", "FILTER(", "UNIQUE("]
    sheet_set = set(wb.sheetnames)
    sheet_ref_pat = re.compile(r"'([^']+)'![A-Z$]+[0-9$]+")

    fcnt = 0
    for name in wb.sheetnames:
        ws = wb[name]
        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                val = ws.cell(r, c).value
                if isinstance(val, str):
                    for tok in bad_tokens:
                        assert tok not in val, f"错误标记 {tok} in {name}!R{r}C{c}"
                    if val.startswith("="):
                        fcnt += 1
                        up = val.upper()
                        for bf in banned_funcs:
                            assert bf not in up, f"禁用函数 {bf} in {name}!R{r}C{c}"
                        assert val.count("(") == val.count(")"), f"括号失衡 {name}!R{r}C{c}"
                        for m in sheet_ref_pat.finditer(val):
                            assert m.group(1) in sheet_set, f"跨表引用不存在 '{m.group(1)}' in {name}!R{r}C{c}"

    for prot in [
        "RD_输入模版-v4.0.xlsx",
        "VAVE-组件成本标准计算工具-v4.0.xlsx",
        "VE-V8-实操工作台-v4.1.xlsx",
        "VAVE方法论与实操工作台执行指导手册-v4.0.md",
    ]:
        assert os.path.exists(os.path.join(BASE_DIR, prot)), f"核心交付资产丢失: {prot}"
    print(f"  -> PASS (扫描 {fcnt} 个公式全部健康无误)")


def test_9_nine_standalone_sops_bidirectional():
    print("[TEST 9] 9份独立透明SOP文件完整性与工作表双向一致性测试 ...")
    sop_dir = os.path.join(BASE_DIR, "SOPs")
    expected_sops = [
        ("SOP-E1-成本检出与四段式估算标准.md", ["01-边界治理与成本字典", "P0-输入体检与立项章程", "P1-三级成本检出与占比基线"]),
        ("SOP-E2-三层功能分级FAST与5人评分标准.md", ["P0-输入体检与立项章程", "P2a-功能定义与四问判定树", "P2d-精简精准FAST图与路由"]),
        ("SOP-E3-方案五维评价FMEA与三账ROI门禁标准.md", ["P4-基准对照评价与FMEA", "P5-工程提案与三账ROI闭环", "P6-管理层决策与防自签", "P7-ECN实施与实绩核销"]),
        ("SOP-E4-多专业客观打分标准与组件功能成本分配规范.md", ["P2b-5人跨领域强制评分", "P2c-组件价值诊断矩阵"]),
        ("SOP-I1-第一性原理降本创新流程.md", ["P3-1-创新页-第一性原理"]),
        ("SOP-I2-TRIZ矛盾矩阵与裁剪实操流程.md", ["P3-2-创新页-TRIZ矛盾与裁剪"]),
        ("SOP-I3-竞品拆解与跨行业对标流程.md", ["P3-3-创新页-竞品拆解对标"]),
        ("SOP-I4-DFMA四问与ECRS精简流程.md", ["P3-4-创新页-DFMA与ECRS"]),
        ("SOP-I5-材工切换与BOP平台化流程.md", ["P3-5-创新页-材工切换与平台化"]),
    ]
    wb = openpyxl.load_workbook(eng.WORKBOOK_V4_PATH, data_only=False)
    sheet_set = set(wb.sheetnames)
    for fname, req_sheets in expected_sops:
        fpath = os.path.join(sop_dir, fname)
        assert os.path.exists(fpath), f"缺少 SOP 文件: {fname}"
        with open(fpath, encoding="utf-8") as f:
            txt = f.read()
        for sec in ["## 1.", "## 2.", "## 3.", "## 4.", "## 附录"]:
            assert sec in txt, f"{fname} 缺少 {sec} 章节"
        for sh in req_sheets:
            assert sh in sheet_set and sh in txt, f"{fname} 未精确映射工作表 {sh}"
    print("  -> PASS (9份SOP四段+附录结构完整且与19表双向对齐)")


def test_10_multilevel_topology_and_stage1_gate():
    print("[TEST 10] L2主分析锁定、边界开关、IF-01~03及P4 Stage1安全拦截测试 ...")
    wb = openpyxl.load_workbook(eng.WORKBOOK_V4_PATH, data_only=False)
    ws_p0 = wb["P0-输入体检与立项章程"]
    assert str(ws_p0.cell(17, 3).value or "").startswith("L2_SUBASSEMBLY_PRIMARY")
    assert ws_p0.cell(18, 3).value in ("L1_FULL", "L2_SINGLE")

    ws_p2a = wb["P2a-功能定义与四问判定树"]
    iface_txt = " ".join(str(ws_p2a.cell(r, 5).value or "") for r in range(7, 16))
    for tok in ["IF-01", "IF-02", "IF-03"]:
        assert tok in iface_txt, f"P2a 缺少横向接口 {tok}"

    ws_p4 = wb["P4-基准对照评价与FMEA"]
    assert ws_p4.cell(7, 1).value == "BASELINE"
    assert ws_p4.cell(23, 4).value == "REJECT", "IDEA-MPS-04 违规棘爪减薄必须触发 Stage1 REJECT"
    print("  -> PASS")


def test_11_standalone_cost_calculator_and_mandatory_blocking():
    print("[TEST 11] 独立成本计算工具(5表公式健康) & 必填缺失硬阻断负向演练测试 ...")
    tool_path = calc.COST_CALC_WB_PATH
    assert os.path.exists(tool_path), f"缺少独立成本计算工具: {tool_path}"
    wb_tool = openpyxl.load_workbook(tool_path, data_only=False)
    expected_sheets = [
        "00-使用规范与必填规则",
        "01-输入导入与前置缺失阻断",
        "02-公开透明参数基准库",
        "03-四段式标准成本与占比输出",
        "04-缺失阻断负向演练样例",
    ]
    assert wb_tool.sheetnames == expected_sheets, f"工具工作表结构不符: {wb_tool.sheetnames}"

    # Static formula health check across tool workbook
    bad_tokens = ["#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!"]
    banned_funcs = ["XLOOKUP(", "TEXTJOIN(", "XMATCH(", "FILTER(", "UNIQUE("]
    tf_cnt = 0
    for name in wb_tool.sheetnames:
        ws = wb_tool[name]
        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                val = ws.cell(r, c).value
                if isinstance(val, str):
                    for tok in bad_tokens:
                        assert tok not in val, f"CostTool 错误 {tok} in {name}!R{r}C{c}"
                    if val.startswith("="):
                        tf_cnt += 1
                        up = val.upper()
                        for bf in banned_funcs:
                            assert bf not in up, f"CostTool 禁用函数 {bf} in {name}!R{r}C{c}"
                        assert val.count("(") == val.count(")"), f"CostTool 括号失衡 {name}!R{r}C{c}"

    ws_01 = wb_tool["01-输入导入与前置缺失阻断"]
    ws_03 = wb_tool["03-四段式标准成本与占比输出"]
    ws_04 = wb_tool["04-缺失阻断负向演练样例"]
    assert "COUNTIF" in str(ws_01["B5"].value or "")
    assert "01-输入导入与前置缺失阻断'!$B$5=0" in str(ws_03["K28"].value or "")
    assert "COUNTIF" in str(ws_04["B5"].value or "")
    assert "BLOCKED" in str(ws_04["W8"].value or "")

    # Negative Python blocking test: strip unit_net_wt_kg and material_grade from a Make part
    bad_item = calc.BomItem(
        row_idx=99,
        bom_level=3,
        module="车门闭锁系统",
        parent_part_no="SUB-TEST-01",
        part_no="CMP-BAD-01",
        part_name="缺失净重自制测试件",
        qty_per_parent=1.0,
        make_or_buy="自制件",
        material_grade="",
        process_family="stamping",
        unit_net_wt_kg=None,
        thickness_mm=None,
        surface_area_m2=None,
        hole_count=None,
        weld_count=None,
        finish_intent="",
        unit_cost_cny=None,
        cost_source="",
        function_hint="",
        safety_reg_flag="N",
        visibility_zone="C-隐蔽不可见",
        note="",
    )
    chk = calc.check_mandatory_fields([bad_item], strict_v4=True)
    assert chk["status"] == "BLOCKED" and chk["missing_count"] == 1
    miss_fields = chk["missing_records"][0]["missing_fields"]
    assert "单件净重_kg[自制必填]" in miss_fields and "材料牌号[自制必填]" in miss_fields

    # Ensure estimate_cost_baseline raises ValueError instead of fabricating
    bad_grp = copy.deepcopy(calc.validate_bom_input(eng.NEW_RD_TEMPLATE).assemblies["ASSY-ELATCH-01"])
    bad_grp["leaf_parts"][0].unit_net_wt_kg = None
    bad_grp["leaf_parts"][0].material_grade = ""
    raised = False
    try:
        calc.estimate_cost_baseline(bad_grp)
    except ValueError:
        raised = True
    assert raised, "缺少自制件净重/材料时必须抛出 ValueError 硬阻断，禁止编造降级数字!"
    print(f"  -> PASS (独立计算工具5表/{tf_cnt}条公式健康 + Python/Excel双重缺失硬阻断验证成功)")


def test_12_e2e_guide_sync_and_objective_rules():
    print("[TEST 12] 执行指导手册同步 & 独立计算工具正向输出一致性测试 ...")
    res_pkg = calc.calculate_standard_costs(eng.NEW_RD_TEMPLATE)
    assert res_pkg["status"] == "PASS"
    el_res = res_pkg["results"]["ASSY-ELATCH-01"]
    assert len(el_res["lines"]) == 22
    assert abs(sum(el_res["l2_summary"].values()) - 1.0) < 1e-9

    guide_path = os.path.join(BASE_DIR, "VAVE方法论与实操工作台执行指导手册-v4.0.md")
    assert os.path.exists(guide_path)
    with open(guide_path, encoding="utf-8") as f:
        g_txt = f.read()
    for must_kw in [
        "L2",
        "VAVE-组件成本标准计算工具-v4.0.xlsx",
        "SOP-E4",
        "RULE-1",
        "RULE-4",
        "cost_calculator_v4.py",
    ]:
        assert must_kw in g_txt, f"执行指导手册缺失关键词: {must_kw}"
    print("  -> PASS")


def main():
    test_1_dual_version_input_and_mandatory_audit()
    test_2_three_layer_bom_no_double_counting()
    test_3_three_mode_anti_fabrication()
    test_4_five_expert_6x6_scoring_and_objective_criteria()
    test_5_l2_primary_and_rule_based_vi_conservation()
    test_6_three_lane_fast_chart()
    test_7_six_page_innovation_convergence_with_hierarchy()
    test_8_workbook_formula_health_and_protection()
    test_9_nine_standalone_sops_bidirectional()
    test_10_multilevel_topology_and_stage1_gate()
    test_11_standalone_cost_calculator_and_mandatory_blocking()
    test_12_e2e_guide_sync_and_objective_rules()
    print("\nALL 12 VERIFICATION TESTS PASSED!")


if __name__ == "__main__":
    main()
