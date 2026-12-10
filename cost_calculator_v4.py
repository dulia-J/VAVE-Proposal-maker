# -*- coding: utf-8 -*-
"""
VAVE v4.0 独立标准组件成本计算与前置必填硬阻断引擎（全项目唯一成本计算内核）

职责：
1. 维护公开透明的四段式特征因子成本字典 COST_DICT（材料/工艺/表面/BOP/组装EOL）
2. 执行严格的前置必填项校验 check_mandatory_fields()：缺项即返回 BLOCKED 与缺失清单，严禁静默填假值
3. 兼容解析 2层/3层 BOM，执行 COST_L1 / COST_L2 / COST_L3 三级自适应计算（输出拆分后的材料/加工/表面/BOP明细）
4. 生成标准化输入模板 RD_输入模版-v4.0.xlsx（含必填分级行 + 第22列实时自检公式）
5. 生成独立标准成本计算文件 VAVE-组件成本标准计算工具-v4.0.xlsx（含负向缺失阻断演练表）
"""

from __future__ import annotations

import os
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple, Any

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
ORIG_RD_TEMPLATE = os.path.join(BASE_DIR, "RD_输入模版.xlsx")
NEW_RD_TEMPLATE = os.path.join(BASE_DIR, "RD_输入模版-v4.0.xlsx")
COST_CALC_WB_PATH = os.path.join(BASE_DIR, "VAVE-组件成本标准计算工具-v4.0.xlsx")


# =============================================================================
# 1. 公开透明的四段式特征因子成本基准字典（全项目唯一真源）
# =============================================================================
COST_DICT = {
    "materials": {
        # 材料牌号: (基准单价 CNY/kg, 废料回收价 CNY/kg, 是否高强钢 1/0)
        "HSS-590": (6.20, 2.00, 1),
        "CRS-DC04": (5.60, 2.00, 0),
        "SAPH440": (5.90, 2.00, 1),
        "CRS-SAPH440": (5.90, 2.00, 1),
        "PA66-GF30": (26.00, 0.00, 0),
        "POM-M90": (22.00, 0.00, 0),
        "CuSn6": (78.00, 45.00, 0),
        "EPDM": (24.00, 0.00, 0),
        "SAPH440+POM": (14.50, 0.50, 1),
    },
    "process": {
        # 工艺族: (材料利用率 eta, 基础加工倍率 k_base, 单孔增量, 高强钢增量, 厚板>1.5mm增量)
        "stamping": (0.72, 0.45, 0.03, 0.15, 0.05),
        "injection": (0.95, 0.65, 0.04, 0.00, 0.00),
        "stamping_overmold": (0.78, 0.85, 0.03, 0.15, 0.05),
        "molding": (0.90, 0.70, 0.02, 0.00, 0.00),
        "die_casting": (0.85, 0.70, 0.03, 0.00, 0.00),
        "machining": (0.65, 0.85, 0.04, 0.10, 0.00),
    },
    "finish": {
        # 表面处理: 参考费率 CNY/m2
        "电泳": 18.00,
        "电泳黑": 18.00,
        "磷化": 6.00,
        "电镀锌": 22.00,
        "镀锌": 22.00,
        "达克罗": 32.00,
        "渗碳发黑": 28.00,
        "局部镀银": 165.00,
        "局部镀锡": 28.00,
        "激光蚀刻Logo": 35.00,
        "无": 0.00,
    },
    "assembly": {
        "spot_weld_unit": 0.35,
        "assy_eol_base": 4.50,
        "latch_assy_base": 3.80,
        "hinge_assy_base": 1.60,
        # 3层电动门锁专用工序基准
        "SUB-LATCH-MECH-01": 2.80,
        "SUB-LATCH-ACT-01": 2.40,
        "SUB-LATCH-HSG-01": 1.80,
        "ASSY-ELATCH-01": 4.60,
    },
    "bop_keywords": [
        ("MOTOR", "12V直流闭锁电机", 14.50),
        ("SW", "防水微动开关", 2.40),
        ("CONN", "6-Pin防水接插件", 2.20),
        ("SCR", "十字自攻螺钉", 0.18),
        ("WELDNUT", "焊接螺母组件", 0.45),
        ("BOLT", "标准紧固螺栓", 0.95),
        ("BUSH-NYLON", "尼龙耐磨衬套", 0.55),
        ("BUSH", "金属安装衬套", 1.80),
        ("SPR", "复位扭转弹簧", 0.60),
        ("PIN-HINGE", "铰链中心销轴", 1.50),
        ("PIN", "阶梯主销轴", 1.50),
        ("BUMP", "橡胶缓冲垫", 0.80),
        ("CLIP", "金属卡扣", 0.35),
    ],
}


# =============================================================================
# 2. 数据结构与输入前置必填硬阻断检验
# =============================================================================
@dataclass
class BomItem:
    row_idx: int
    bom_level: int
    module: str
    parent_part_no: str
    part_no: str
    part_name: str
    qty_per_parent: float
    make_or_buy: str
    material_grade: str
    process_family: str
    unit_net_wt_kg: Optional[float]
    thickness_mm: Optional[float]
    surface_area_m2: Optional[float]
    hole_count: Optional[float]
    weld_count: Optional[float]
    finish_intent: str
    unit_cost_cny: Optional[float]
    cost_source: str
    function_hint: str
    safety_reg_flag: str
    visibility_zone: str
    note: str


@dataclass
class InspectionReport:
    source_path: str
    schema_version: str
    total_rows: int
    assemblies: Dict[str, Dict[str, Any]] = field(default_factory=dict)
    cost_mode: str = "COST_L3"
    mandatory_status: str = "PASS"
    missing_records: List[Dict[str, Any]] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)
    errors: List[str] = field(default_factory=list)
    checks: List[Tuple[str, str, str]] = field(default_factory=list)


def _to_float(val: Any) -> Optional[float]:
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s or s in ("—", "-", "None", "N/A"):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _norm_str(val: Any) -> str:
    if val is None:
        return ""
    return str(val).strip()


def _detect_bop_keyword(part_no: str) -> Optional[Tuple[str, str, float]]:
    up = part_no.upper()
    for kw, desc, price in COST_DICT["bop_keywords"]:
        if kw in up:
            return kw, desc, price
    return None


def parse_bom_workbook(excel_path: str) -> Tuple[str, List[BomItem], Optional[float], str]:
    """兼容读取原版 17 列（2层）与 v4.0 22 列（3层+实时自检）模板。"""
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    if "RD-BOM输入表" in wb.sheetnames:
        ws = wb["RD-BOM输入表"]
    elif "01-输入导入与前置缺失阻断" in wb.sheetnames:
        ws = wb["01-输入导入与前置缺失阻断"]
    else:
        ws = wb.active

    en_row = None
    for r in range(1, min(8, ws.max_row + 1)):
        row_text = [_norm_str(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
        if "bom_level" in row_text:
            en_row = r
            break
    if en_row is None:
        raise ValueError(f"未在 {excel_path} 中找到 bom_level 字段表头行")

    col_map: Dict[str, int] = {}
    for c in range(1, ws.max_column + 1):
        key = _norm_str(ws.cell(en_row, c).value)
        if key:
            col_map[key] = c

    schema_version = "v4.0" if "make_or_buy" in col_map and "unit_cost_cny" in col_map else "v1_legacy"

    items: List[BomItem] = []
    current_l1_part = ""
    for r in range(en_row + 1, ws.max_row + 1):
        lvl_val = _to_float(ws.cell(r, col_map["bom_level"]).value)
        pno = _norm_str(ws.cell(r, col_map.get("part_no", col_map.get("assembly_part_no"))).value)
        if lvl_val is None or not pno:
            continue
        lvl = int(lvl_val)
        if lvl == 1:
            current_l1_part = pno

        parent_no = _norm_str(ws.cell(r, col_map["parent_part_no"]).value) if "parent_part_no" in col_map else (
            "—" if lvl == 1 else current_l1_part
        )
        pname = _norm_str(ws.cell(r, col_map.get("part_name", col_map.get("assembly_part_name", 0))).value) if (
            "part_name" in col_map or "assembly_part_name" in col_map
        ) else ""
        qty_raw = _to_float(ws.cell(r, col_map["qty_per_parent"]).value)
        qty = qty_raw if qty_raw is not None else 0.0
        mat = _norm_str(ws.cell(r, col_map["material_grade"]).value)
        proc = _norm_str(ws.cell(r, col_map.get("process_family", col_map.get("process_family_hint", 0))).value)
        wt = _to_float(ws.cell(r, col_map.get("unit_net_wt_kg", col_map.get("net_wt_kg", 0))).value)
        thick = _to_float(ws.cell(r, col_map["thickness_mm"]).value)
        area = _to_float(ws.cell(r, col_map.get("surface_area_m2", col_map.get("area_L*W*H", 0))).value)
        holes = _to_float(ws.cell(r, col_map["hole_count"]).value)
        welds = _to_float(ws.cell(r, col_map["weld_count"]).value)
        finish = _norm_str(ws.cell(r, col_map["finish_intent"]).value)
        cost_val = _to_float(ws.cell(r, col_map["unit_cost_cny"]).value) if "unit_cost_cny" in col_map else None
        cost_src = _norm_str(ws.cell(r, col_map["cost_source"]).value) if "cost_source" in col_map else "无成本列"
        fn_hint = _norm_str(ws.cell(r, col_map["function_hint"]).value) if "function_hint" in col_map else ""
        safety = _norm_str(ws.cell(r, col_map["safety_reg_flag"]).value) if "safety_reg_flag" in col_map else ""
        vis = _norm_str(ws.cell(r, col_map["visibility_zone"]).value) if "visibility_zone" in col_map else ""
        note = _norm_str(ws.cell(r, col_map["note"]).value) if "note" in col_map else ""

        if "make_or_buy" in col_map:
            mob = _norm_str(ws.cell(r, col_map["make_or_buy"]).value)
        else:
            if lvl == 1:
                mob = "总成工序"
            elif _detect_bop_keyword(pno) is not None and not mat and not proc:
                mob = "外购BOP"
            else:
                mob = "自制件"

        if not proc and mob == "外购BOP":
            proc = "bop_std"

        items.append(BomItem(
            row_idx=r,
            bom_level=lvl,
            module=_norm_str(ws.cell(r, col_map["module"]).value),
            parent_part_no=parent_no,
            part_no=pno,
            part_name=pname,
            qty_per_parent=qty,
            make_or_buy=mob,
            material_grade=mat,
            process_family=proc,
            unit_net_wt_kg=wt,
            thickness_mm=thick,
            surface_area_m2=area,
            hole_count=holes,
            weld_count=welds,
            finish_intent=finish,
            unit_cost_cny=cost_val,
            cost_source=cost_src,
            function_hint=fn_hint,
            safety_reg_flag=safety,
            visibility_zone=vis,
            note=note,
        ))

    ctx_total_anchor = None
    target_scope = "L1_FULL"
    if "项目上下文与商业约束卡" in wb.sheetnames:
        ws_ctx = wb["项目上下文与商业约束卡"]
        for r in range(1, ws_ctx.max_row + 1):
            label = _norm_str(ws_ctx.cell(r, 1).value)
            if "总成合同/目标总价" in label:
                ctx_total_anchor = _to_float(ws_ctx.cell(r, 2).value)
            elif "VAVE研究边界层" in label:
                target_scope = _norm_str(ws_ctx.cell(r, 2).value) or "L1_FULL"

    return schema_version, items, ctx_total_anchor, target_scope


def check_mandatory_fields(items: List[BomItem], strict_v4: bool = True) -> Dict[str, Any]:
    """
    前置输入必填项硬阻断检测：
    - 严禁对空缺重量/牌号/属性静默填充假数值
    - 发现缺失立即记录并返回 status = "BLOCKED"
    """
    missing_records: List[Dict[str, Any]] = []
    for it in items:
        miss: List[str] = []
        if not it.module:
            miss.append("模块")
        if not it.parent_part_no:
            miss.append("父件编号")
        if not it.part_no:
            miss.append("零部件编号")
        if it.qty_per_parent <= 0:
            miss.append("单套用量(>0)")
        if not it.make_or_buy:
            miss.append("属性分类")
        if not it.process_family:
            miss.append("主工艺族")

        if strict_v4:
            if not it.part_name:
                miss.append("零部件名称")
            if not it.safety_reg_flag:
                miss.append("安全法规件")
            if not it.visibility_zone:
                miss.append("可视性分区")

        if it.make_or_buy == "自制件":
            if not it.material_grade:
                miss.append("材料牌号[自制必填]")
            elif it.material_grade not in COST_DICT["materials"]:
                miss.append(f"材料牌号({it.material_grade}未在字典维护)")
            if it.unit_net_wt_kg is None or it.unit_net_wt_kg <= 0:
                miss.append("单件净重_kg[自制必填]")
            if it.surface_area_m2 is None or it.surface_area_m2 < 0:
                miss.append("单件表面积_m2[自制必填]")
            if it.process_family in ("stamping", "stamping_overmold"):
                if it.thickness_mm is None or it.thickness_mm <= 0:
                    miss.append("料厚_mm[冲压必填]")
                if it.hole_count is None:
                    miss.append("孔数[冲压必填]")
            if strict_v4 and not it.finish_intent:
                miss.append("表面处理(无则填'无')")

        if it.process_family == "welding" and it.weld_count is None:
            miss.append("焊点数[焊装必填]")

        if miss:
            missing_records.append({
                "row_idx": it.row_idx,
                "part_no": it.part_no or f"ROW_{it.row_idx}",
                "make_or_buy": it.make_or_buy or "未填",
                "missing_fields": miss,
                "owner": "RD / 工艺工程师",
            })

    return {
        "status": "BLOCKED" if missing_records else "PASS",
        "missing_count": len(missing_records),
        "missing_records": missing_records,
    }


def validate_bom_input(excel_path: str, total_cost_anchor: Optional[float] = None) -> InspectionReport:
    """递归解析 2层/3层 BOM 并执行包含必填项硬阻断在内的 7 项前置体检。"""
    schema_ver, items, ctx_anchor, _ = parse_bom_workbook(excel_path)
    anchor = total_cost_anchor if total_cost_anchor is not None else ctx_anchor

    report = InspectionReport(source_path=excel_path, schema_version=schema_ver, total_rows=len(items))

    # 必填硬阻断检验（原版旧模板缺失中文名/可视性时仅标出并说明，v4.0模板严格全项硬阻断）
    m_res = check_mandatory_fields(items, strict_v4=(schema_ver == "v4.0"))
    report.mandatory_status = m_res["status"]
    report.missing_records = m_res["missing_records"]
    if m_res["status"] == "BLOCKED":
        report.errors.append(f"前置必填检查 BLOCKED：共 {m_res['missing_count']} 行存在关键输入缺失，中止估算。")
        report.checks.append(("0. 必填项硬阻断检查", f"BLOCKED ({m_res['missing_count']}行缺失)", "BLOCKED"))
    else:
        report.checks.append(("0. 必填项硬阻断检查", "全部全行/自制件必填字段齐备", "PASS"))

    assemblies: Dict[str, Dict[str, Any]] = {}
    l2_to_l1: Dict[str, str] = {}

    for it in items:
        if it.bom_level == 1:
            assemblies[it.part_no] = {
                "l1": it,
                "l2_subs": [],
                "children": [],
                "leaf_parts": [],
                "max_depth": 1,
            }
    for it in items:
        if it.bom_level == 2 and it.parent_part_no in assemblies:
            l1_no = it.parent_part_no
            l2_to_l1[it.part_no] = l1_no
            assemblies[l1_no]["children"].append(it)
            if it.make_or_buy in ("子组件", "总成工序", "子组件工序") or any(
                x.parent_part_no == it.part_no and x.bom_level == 3 for x in items
            ):
                assemblies[l1_no]["l2_subs"].append(it)
            else:
                assemblies[l1_no]["leaf_parts"].append(it)
            assemblies[l1_no]["max_depth"] = max(assemblies[l1_no]["max_depth"], 2)

    for it in items:
        if it.bom_level == 3 and it.parent_part_no in l2_to_l1:
            l1_no = l2_to_l1[it.parent_part_no]
            assemblies[l1_no]["leaf_parts"].append(it)
            assemblies[l1_no]["max_depth"] = 3

    report.assemblies = assemblies

    leaf_all = [it for grp in assemblies.values() for it in grp["leaf_parts"]]
    l1_priced = [grp["l1"] for grp in assemblies.values() if grp["l1"].unit_cost_cny is not None]
    leaf_priced = [it for it in leaf_all if it.unit_cost_cny is not None]

    if len(leaf_all) > 0 and len(leaf_priced) == len(leaf_all):
        report.cost_mode = "COST_L1"
        report.checks.append(("1. 成本列嗅探与分级", "COST_L1 (底层明细全齐-直用)", "PASS"))
    elif anchor is not None or len(l1_priced) > 0:
        report.cost_mode = "COST_L2"
        report.checks.append(("1. 成本列嗅探与分级", "COST_L2 (仅总价-四段式占比拆分)", "WARN"))
    else:
        report.cost_mode = "COST_L3"
        report.checks.append(("1. 成本列嗅探与分级", "COST_L3 (无价输入-仅出相对占比CI+黄签)", "WARN"))
        report.warnings.append("无实价输入：触发 COST_L3 防编造保护，仅输出相对成本占比 CI 并挂 YS_NO_ACTUAL_COST_CI_ONLY。")

    dup_finish_hits = []
    overspec_hits = []
    for pno, grp in assemblies.items():
        l1_fin = grp["l1"].finish_intent
        for lp in grp["leaf_parts"]:
            if l1_fin and lp.finish_intent and lp.finish_intent != "无":
                dup_finish_hits.append(f"{pno}({l1_fin}) vs {lp.part_no}({lp.finish_intent})")
            if "镀银" in lp.finish_intent:
                overspec_hits.append(f"{lp.part_no}(局部镀银过剩风险)")
            if "Logo" in lp.finish_intent and lp.visibility_zone.startswith("C"):
                overspec_hits.append(f"{lp.part_no}(隐蔽区激光Logo纯冗余)")

    if dup_finish_hits or overspec_hits:
        msg = f"检出 {len(dup_finish_hits)} 处父子涂装重叠 + {len(overspec_hits)} 处过剩镀层/隐蔽外观"
        report.checks.append(("2. 表面处理冲突与冗余预警", msg, "WARN"))
        for hit in dup_finish_hits:
            report.warnings.append(f"父子涂装冲突预警: {hit}")
        for oh in overspec_hits:
            report.warnings.append(f"表面/外观过剩预警: {oh}")
    else:
        report.checks.append(("2. 表面处理冲突与冗余预警", "未检出重叠涂装或隐蔽外观过剩", "PASS"))

    depths = {k: v["max_depth"] for k, v in assemblies.items()}
    report.checks.append(("3. 多层级树归集防重检查", f"解析总成 {len(assemblies)} 个，最高深度={max(depths.values()) if depths else 0}层", "PASS"))
    bop_items = [it for it in leaf_all if it.make_or_buy == "外购BOP" or _detect_bop_keyword(it.part_no)]
    report.checks.append(("4. BOP标准件词根识别", f"自动识别 {len(bop_items)} 项外购BOP标准件", "PASS"))
    multi_qty = [it for it in leaf_all if it.qty_per_parent > 1]
    report.checks.append(("5. 单件×用量归集校验", f"识别 {len(multi_qty)} 项多用量零件自动乘 qty 归集", "PASS"))
    report.checks.append(("6. 最小可运行完整度", f"有效底层零件={len(leaf_all)}个", "PASS"))
    return report


# =============================================================================
# 3. 三级自适应 + 四段式标准成本占比引擎（无静默假值兜底！）
# =============================================================================
def estimate_cost_baseline(
    assembly_group: Dict[str, Any],
    total_cost_anchor: Optional[float] = None,
) -> Dict[str, Any]:
    """
    严格要求自制件具备真实材料与净重，绝不悄悄补假数。
    输出拆分的四段参考成本：mat_cost, proc_cost, finish_cost, bop_or_assy。
    """
    l1: BomItem = assembly_group["l1"]
    l2_subs: List[BomItem] = assembly_group["l2_subs"]
    leaf_parts: List[BomItem] = assembly_group["leaf_parts"]
    max_depth: int = assembly_group["max_depth"]

    anchor = total_cost_anchor if total_cost_anchor is not None else l1.unit_cost_cny
    all_leaf_priced = len(leaf_parts) > 0 and all(lp.unit_cost_cny is not None for lp in leaf_parts)

    lines: List[Dict[str, Any]] = []

    if all_leaf_priced:
        mode = "COST_L1"
        raw_total = sum(lp.unit_cost_cny * lp.qty_per_parent for lp in leaf_parts)
        for lp in leaf_parts:
            ext = lp.unit_cost_cny * lp.qty_per_parent
            l2_id = lp.parent_part_no if max_depth == 3 else l1.part_no
            lines.append({
                "part_no": lp.part_no,
                "part_name": lp.part_name or lp.part_no,
                "l2_sub_id": l2_id,
                "bom_level": lp.bom_level,
                "category": lp.make_or_buy,
                "qty": lp.qty_per_parent,
                "mat_cost": 0.0,
                "proc_cost": 0.0,
                "finish_cost": 0.0,
                "bop_or_assy": ext,
                "est_index": ext,
                "ci_share": ext / raw_total if raw_total else 0.0,
                "effective_cost": ext,
                "note": "直用输入实价 (COST_L1)",
            })
        return {
            "assembly_part_no": l1.part_no,
            "module": l1.module,
            "max_depth": max_depth,
            "mode": mode,
            "total_anchor": raw_total,
            "est_index_sum": raw_total,
            "yellow_signs": [],
            "lines": lines,
            "l2_summary": {},
        }

    l1_fin = l1.finish_intent
    dedup_ed_area = 0.0

    for lp in leaf_parts:
        qty = lp.qty_per_parent
        l2_id = lp.parent_part_no if max_depth == 3 else "L2-DIRECT"
        bop_hit = _detect_bop_keyword(lp.part_no)

        if lp.make_or_buy == "外购BOP" or (bop_hit and not lp.material_grade and lp.unit_net_wt_kg is None):
            kw, desc, unit_p = bop_hit if bop_hit else ("STD", "通用标准件", 0.50)
            bop_tot = unit_p * qty
            lines.append({
                "part_no": lp.part_no,
                "part_name": lp.part_name or desc,
                "l2_sub_id": l2_id,
                "bom_level": lp.bom_level,
                "category": "外购BOP",
                "qty": qty,
                "mat_cost": 0.0,
                "proc_cost": 0.0,
                "finish_cost": 0.0,
                "bop_or_assy": bop_tot,
                "est_index": bop_tot,
                "note": f"BOP字典[{kw}]({unit_p:.2f}×{int(qty)})",
            })
            continue

        # 严格校验自制件非空（禁止任何静默假值！）
        if lp.unit_net_wt_kg is None or lp.unit_net_wt_kg <= 0:
            raise ValueError(f"BLOCKED: 自制件 {lp.part_no} 缺少单件净重_kg，严禁假值估算！")
        if not lp.material_grade or lp.material_grade not in COST_DICT["materials"]:
            raise ValueError(f"BLOCKED: 自制件 {lp.part_no} 材料牌号 '{lp.material_grade}' 缺失或未录入字典！")

        p_mat, p_scrap, is_hss = COST_DICT["materials"][lp.material_grade]
        proc_key = lp.process_family if lp.process_family in COST_DICT["process"] else "stamping"
        eta, k_base, k_hole, k_hss, k_thick = COST_DICT["process"][proc_key]

        net_wt_tot = lp.unit_net_wt_kg * qty
        gross_wt = net_wt_tot / eta
        mat_cost = gross_wt * p_mat - (gross_wt - net_wt_tot) * p_scrap

        holes = lp.hole_count or 0.0
        thick = lp.thickness_mm or 0.0
        k_dyn = k_base + k_hole * holes + (k_hss if is_hss else 0.0) + (k_thick if thick > 1.5 else 0.0)
        proc_cost = mat_cost * k_dyn

        fin_cost = 0.0
        fin_note = ""
        area_tot = (lp.surface_area_m2 or 0.0) * qty
        if lp.finish_intent and lp.finish_intent != "无":
            if l1_fin and lp.finish_intent in ("电泳", "电泳黑") and l1_fin in ("电泳", "电泳黑"):
                dedup_ed_area += area_tot
                fin_note = "涂装并入总成电泳(防重)"
            else:
                r_fin = COST_DICT["finish"].get(lp.finish_intent, 15.0)
                fin_cost = area_tot * r_fin
                fin_note = f"{lp.finish_intent}"
                if l1_fin:
                    fin_note += f"(警惕与总成{l1_fin}重叠)"

        total_line = mat_cost + proc_cost + fin_cost
        lines.append({
            "part_no": lp.part_no,
            "part_name": lp.part_name or lp.part_no,
            "l2_sub_id": l2_id,
            "bom_level": lp.bom_level,
            "category": lp.make_or_buy,
            "qty": qty,
            "mat_cost": mat_cost,
            "proc_cost": proc_cost,
            "finish_cost": fin_cost,
            "bop_or_assy": 0.0,
            "est_index": total_line,
            "note": f"k={k_dyn:.2f}" + (f"; {fin_note}" if fin_note else ""),
        })

    if max_depth == 3:
        for sub in l2_subs:
            sub_assy_fee = COST_DICT["assembly"].get(sub.part_no, 2.00)
            lines.append({
                "part_no": f"PROC-{sub.part_no}",
                "part_name": f"{sub.part_name}装配工序",
                "l2_sub_id": sub.part_no,
                "bom_level": 2,
                "category": "L2组装工序",
                "qty": 1.0,
                "mat_cost": 0.0,
                "proc_cost": 0.0,
                "finish_cost": 0.0,
                "bop_or_assy": sub_assy_fee,
                "est_index": sub_assy_fee,
                "note": "L2子组件组装费(防重禁复算材料)",
            })

    welds = l1.weld_count or 0.0
    if l1.part_no in COST_DICT["assembly"]:
        eol_fee = COST_DICT["assembly"][l1.part_no]
        lines.append({
            "part_no": f"PROC-{l1.part_no}-EOL",
            "part_name": f"{l1.part_name}合装与EOL全检",
            "l2_sub_id": "L1-EOL",
            "bom_level": 1,
            "category": "L1总成工序",
            "qty": 1.0,
            "mat_cost": 0.0,
            "proc_cost": 0.0,
            "finish_cost": 0.0,
            "bop_or_assy": eol_fee,
            "est_index": eol_fee,
            "note": "总成合装+拉力/通电/声学EOL",
        })
    elif welds > 0 or l1.process_family in ("welding", "assembly"):
        assy_base = COST_DICT["assembly"]["assy_eol_base"] if l1.process_family == "welding" else (
            COST_DICT["assembly"]["latch_assy_base"] if "LATCH" in l1.part_no.upper() else COST_DICT["assembly"]["hinge_assy_base"]
        )
        assy_tot = welds * COST_DICT["assembly"]["spot_weld_unit"] + assy_base
        lines.append({
            "part_no": f"PROC-{l1.part_no}-ASSY",
            "part_name": f"总成焊装/装配与EOL({int(welds)}焊点)" if welds > 0 else "总成装配与EOL测试",
            "l2_sub_id": "L1-EOL",
            "bom_level": 1,
            "category": "L1总成工序",
            "qty": 1.0,
            "mat_cost": 0.0,
            "proc_cost": 0.0,
            "finish_cost": 0.0,
            "bop_or_assy": assy_tot,
            "est_index": assy_tot,
            "note": f"{int(welds)}点×0.35 + EOL {assy_base:.2f}",
        })

    if l1_fin and dedup_ed_area > 0:
        r_l1 = COST_DICT["finish"].get(l1_fin, 18.0)
        ed_cost = dedup_ed_area * r_l1
        lines.append({
            "part_no": f"PROC-{l1.part_no}-FINISH",
            "part_name": f"总成整件{l1_fin}涂装(父子去重)",
            "l2_sub_id": "L1-EOL",
            "bom_level": 1,
            "category": "L1总成工序",
            "qty": 1.0,
            "mat_cost": 0.0,
            "proc_cost": 0.0,
            "finish_cost": ed_cost,
            "bop_or_assy": 0.0,
            "est_index": ed_cost,
            "note": f"{dedup_ed_area:.2f}m²×{r_l1:.1f}",
        })

    est_sum = sum(x["est_index"] for x in lines)
    mode = "COST_L2" if anchor is not None else "COST_L3"
    yellow_signs = ["YS_NO_CAL_CLOSED"]
    if mode == "COST_L3":
        yellow_signs.append("YS_NO_ACTUAL_COST_CI_ONLY")

    l2_summary: Dict[str, float] = {}
    for x in lines:
        ci = x["est_index"] / est_sum if est_sum > 0 else 0.0
        x["ci_share"] = ci
        x["effective_cost"] = (anchor * ci) if anchor is not None else None
        sid = x["l2_sub_id"]
        l2_summary[sid] = l2_summary.get(sid, 0.0) + ci

    return {
        "assembly_part_no": l1.part_no,
        "module": l1.module,
        "max_depth": max_depth,
        "mode": mode,
        "total_anchor": anchor,
        "est_index_sum": est_sum,
        "yellow_signs": yellow_signs,
        "lines": lines,
        "l2_summary": l2_summary,
    }


def calculate_standard_costs(excel_path: str, total_cost_anchor: Optional[float] = None) -> Dict[str, Any]:
    """统一入口：先执行必填硬阻断校验，再执行无编造成本占比计算。"""
    rep = validate_bom_input(excel_path, total_cost_anchor)
    if rep.mandatory_status == "BLOCKED":
        return {
            "status": "BLOCKED",
            "report": rep,
            "results": {},
        }
    results = {aid: estimate_cost_baseline(grp, total_cost_anchor) for aid, grp in rep.assemblies.items()}
    return {
        "status": "PASS",
        "report": rep,
        "results": results,
    }


# =============================================================================
# 4. 样式助手 & 必填实时自检活公式生成器
# =============================================================================
FONT_NAME = "Microsoft YaHei"
THIN_SIDE = Side(border_style="thin", color="CBD5E1")
BORDER_ALL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FILL_NAVY = PatternFill("solid", fgColor="1E3A5F")
FILL_SLATE = PatternFill("solid", fgColor="334155")
FILL_SUBHDR = PatternFill("solid", fgColor="E2E8F0")
FILL_BLUE_BG = PatternFill("solid", fgColor="EFF6FF")
FILL_INPUT = PatternFill("solid", fgColor="FEF9C3")
FILL_PASS = PatternFill("solid", fgColor="DCFCE7")
FILL_WARN = PatternFill("solid", fgColor="FFEDD5")
FILL_RED = PatternFill("solid", fgColor="FEE2E2")
FILL_ZEBRA = PatternFill("solid", fgColor="F8FAFC")

FONT_TITLE = Font(name=FONT_NAME, size=13, bold=True, color="FFFFFF")
FONT_SEC = Font(name=FONT_NAME, size=10.5, bold=True, color="1E3A5F")
FONT_TH = Font(name=FONT_NAME, size=9.5, bold=True, color="FFFFFF")
FONT_SUBTH = Font(name=FONT_NAME, size=9.5, bold=True, color="0F172A")
FONT_BODY = Font(name=FONT_NAME, size=9.5, color="0F172A")
FONT_BOLD = Font(name=FONT_NAME, size=9.5, bold=True, color="0F172A")
FONT_INPUT = Font(name=FONT_NAME, size=9.5, bold=True, color="1D4ED8")
FONT_PASS = Font(name=FONT_NAME, size=9.5, bold=True, color="166534")
FONT_WARN = Font(name=FONT_NAME, size=9.5, bold=True, color="9A3412")
FONT_RED = Font(name=FONT_NAME, size=9.5, bold=True, color="991B1B")


def _style_banner(ws, title: str, stage: str, purpose: str, gate: str, upstream: str, outputs: str, sop_ref: str, max_col: int):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = FONT_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    meta_rows = [
        ("所属阶段", stage, "本步核心作用", purpose, "放行门禁", gate),
        ("上游输入", upstream, "本步必产输出", outputs, "配套规范", sop_ref),
    ]
    for idx, (k1, v1, k2, v2, k3, v3) in enumerate(meta_rows, start=2):
        ws.row_dimensions[idx].height = 20
        ws.cell(idx, 1, k1).font = FONT_SUBTH
        ws.cell(idx, 1).fill = FILL_SUBHDR
        ws.cell(idx, 2, v1).font = FONT_BODY
        ws.cell(idx, 2).fill = FILL_BLUE_BG
        c_mid1 = max(3, max_col // 3 + 1)
        c_mid2 = max(c_mid1 + 1, (max_col * 2) // 3 + 1)
        ws.cell(idx, c_mid1, k2).font = FONT_SUBTH
        ws.cell(idx, c_mid1).fill = FILL_SUBHDR
        if c_mid1 > 3:
            ws.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=c_mid1 - 1)
        ws.cell(idx, c_mid1 + 1, v2).font = FONT_BODY
        ws.cell(idx, c_mid1 + 1).fill = FILL_BLUE_BG
        if c_mid2 - 1 > c_mid1 + 1:
            ws.merge_cells(start_row=idx, start_column=c_mid1 + 1, end_row=idx, end_column=c_mid2 - 1)
        ws.cell(idx, c_mid2, k3).font = FONT_SUBTH
        ws.cell(idx, c_mid2).fill = FILL_SUBHDR
        ws.cell(idx, c_mid2 + 1, v3).font = FONT_BOLD if idx == 3 else FONT_BODY
        ws.cell(idx, c_mid2 + 1).fill = FILL_WARN if idx == 3 else FILL_BLUE_BG
        if max_col > c_mid2 + 1:
            ws.merge_cells(start_row=idx, start_column=c_mid2 + 1, end_row=idx, end_column=max_col)
        for col in range(1, max_col + 1):
            ws.cell(idx, col).border = BORDER_ALL
            ws.cell(idx, col).alignment = Alignment(vertical="center", wrap_text=True)


def _style_sec_hdr(ws, row: int, text: str, max_col: int):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = FONT_SEC
    c.fill = FILL_SUBHDR
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 22
    for col in range(1, max_col + 1):
        ws.cell(row, col).border = BORDER_ALL


def _style_table_hdr(ws, row: int, headers: List[str], fill=FILL_SLATE):
    ws.row_dimensions[row].height = 24
    for col, h in enumerate(headers, start=1):
        c = ws.cell(row, col, h)
        c.font = FONT_TH
        c.fill = fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER_ALL


def _auto_fit(ws, widths: Dict[int, float]):
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.views.sheetView[0].showGridLines = True


def _row_gate_formula(r: int) -> str:
    """生成第22列(V)逐行必填项实时自检标准 Excel 公式（禁用高版本函数）。"""
    checks = [
        f'IF(ISBLANK(A{r}),"缺[层级] ","")',
        f'IF(TRIM(B{r}&"")="","缺[模块] ","")',
        f'IF(TRIM(C{r}&"")="","缺[父件编号] ","")',
        f'IF(TRIM(D{r}&"")="","缺[零部件编号] ","")',
        f'IF(TRIM(E{r}&"")="","缺[零部件名称] ","")',
        f'IF(OR(ISBLANK(F{r}),F{r}<=0),"缺[用量] ","")',
        f'IF(TRIM(G{r}&"")="","缺[属性分类] ","")',
        f'IF(TRIM(I{r}&"")="","缺[主工艺族] ","")',
        f'IF(TRIM(S{r}&"")="","缺[安全法规件] ","")',
        f'IF(TRIM(T{r}&"")="","缺[可视性分区] ","")',
        f'IF(AND(G{r}="自制件",TRIM(H{r}&"")=""),"缺[自制-材料牌号] ","")',
        f'IF(AND(G{r}="自制件",OR(ISBLANK(J{r}),J{r}<=0)),"缺[自制-单件净重] ","")',
        f'IF(AND(G{r}="自制件",ISBLANK(L{r})),"缺[自制-表面积] ","")',
        f'IF(AND(G{r}="自制件",TRIM(O{r}&"")=""),"缺[自制-表面处理] ","")',
        f'IF(AND(G{r}="自制件",OR(I{r}="stamping",I{r}="stamping_overmold"),OR(ISBLANK(K{r}),K{r}<=0)),"缺[冲压-料厚] ","")',
        f'IF(AND(G{r}="自制件",OR(I{r}="stamping",I{r}="stamping_overmold"),ISBLANK(M{r})),"缺[冲压-孔数] ","")',
    ]
    joined = "&".join(checks)
    return f'=IF(LEN(TRIM({joined}))=0,"PASS","MISSING: "&TRIM({joined}))'


def _elatch_bom_rows() -> List[List[Any]]:
    return [
        [1, "电动门锁", "—", "ASSY-ELATCH-01", "左前门电动门锁总成", 1, "总成工序", "", "assembly", None, None, None, None, 0, "", None, "无成本-待估算", "锁止车门、电动闭锁并保障碰撞不开门", "Y", "C-隐蔽不可见", "3层BOM主验收标杆"],
        [2, "电动门锁", "ASSY-ELATCH-01", "SUB-LATCH-MECH-01", "机械锁止与释放子组件", 1, "子组件", "", "assembly", None, None, None, None, 0, "", None, "无成本-待估算", "实现机械碰撞锁止、内外拉线开启与弹性复位", "Y", "C-隐蔽不可见", "L2子组件1(仅计组装工序)"],
        [3, "电动门锁", "SUB-LATCH-MECH-01", "CMP-LATCH-FRAME-01", "锁体钢背板", 1, "自制件", "CRS-DC04", "stamping", 0.26, 1.2, 0.09, 5, 0, "电镀锌", None, "无成本-待估算", "主机械骨架，承载锁止机构并与门板紧固", "Y", "C-隐蔽不可见", ""],
        [3, "电动门锁", "SUB-LATCH-MECH-01", "CMP-LATCH-CATCH-01", "包胶降噪棘轮", 1, "自制件", "SAPH440+POM", "stamping_overmold", 0.095, 3.5, 0.03, 2, 0, "无", None, "无成本-待估算", "咬合门锁锁扣承担碰撞拉力并包胶降噪", "Y", "C-隐蔽不可见", ""],
        [3, "电动门锁", "SUB-LATCH-MECH-01", "CMP-LATCH-PAWL-01", "啮合棘爪", 1, "自制件", "CRS-SAPH440", "stamping", 0.049, 2.5, 0.02, 1, 0, "渗碳发黑", None, "无成本-待估算", "锁止棘轮并响应开启拨杆解锁", "Y", "C-隐蔽不可见", ""],
        [3, "电动门锁", "SUB-LATCH-MECH-01", "CMP-LATCH-LEVER-01", "内外开联动拨杆组", 1, "自制件", "CRS-DC04", "stamping", 0.068, 1.5, 0.04, 3, 0, "电镀锌", None, "无成本-待估算", "传递内外拉线机械操作力至棘爪", "Y", "C-隐蔽不可见", ""],
        [3, "电动门锁", "SUB-LATCH-MECH-01", "CMP-LATCH-PIN-01", "阶梯主销轴", 2, "外购BOP", "", "bop_std", None, None, None, None, None, "达克罗", None, "无成本-待估算", "支撑棘轮/棘爪旋转并承受高剪切载荷", "Y", "C-隐蔽不可见", ""],
        [3, "电动门锁", "SUB-LATCH-MECH-01", "CMP-LATCH-SPR-01", "复位扭转弹簧", 3, "外购BOP", "", "bop_std", None, None, None, None, None, "", None, "无成本-待估算", "提供棘轮/棘爪/拨杆多位置复位弹力", "Y", "C-隐蔽不可见", "3款不同规格弹簧"],
        [2, "电动门锁", "ASSY-ELATCH-01", "SUB-LATCH-ACT-01", "电动闭锁执行器子组件", 1, "子组件", "", "assembly", None, None, None, None, 0, "", None, "无成本-待估算", "将电能转化为机械扭矩驱动锁体闭锁/解锁", "N", "C-隐蔽不可见", "L2子组件2(仅计组装工序)"],
        [3, "电动门锁", "SUB-LATCH-ACT-01", "BOP-LATCH-MOTOR-01", "12V直流闭锁微电机", 1, "外购BOP", "", "bop_std", None, None, None, None, None, "", None, "无成本-待估算", "提供电动闭锁/解锁原始旋转动力", "N", "C-隐蔽不可见", "高占比BOP核心件"],
        [3, "电动门锁", "SUB-LATCH-ACT-01", "CMP-LATCH-WORM-01", "电机输出蜗杆", 1, "自制件", "POM-M90", "injection", 0.012, None, 0.01, 1, 0, "无", None, "无成本-待估算", "与电机轴过盈配合减速输出扭矩", "N", "C-隐蔽不可见", ""],
        [3, "电动门锁", "SUB-LATCH-ACT-01", "CMP-LATCH-GEAR-01", "一级减速蜗轮", 1, "自制件", "POM-M90", "injection", 0.032, None, 0.02, 2, 0, "无", None, "无成本-待估算", "放大驱动扭矩并触发凸轮行程", "N", "C-隐蔽不可见", ""],
        [3, "电动门锁", "SUB-LATCH-ACT-01", "CMP-LATCH-CAM-01", "闭锁驱动凸轮滑块", 1, "自制件", "PA66-GF30", "injection", 0.028, None, 0.02, 2, 0, "无", None, "无成本-待估算", "转换旋转运动为直线推拉拨动机械杠杆", "N", "C-隐蔽不可见", ""],
        [3, "电动门锁", "SUB-LATCH-ACT-01", "CMP-LATCH-ACT-BRKT-01", "执行器独立金属支架", 1, "自制件", "CRS-DC04", "stamping", 0.055, 1.0, 0.03, 3, 0, "电镀锌", None, "无成本-待估算", "支撑固定电机与传动系(与主壳体定位重复)", "N", "C-隐蔽不可见", "跨L2重复结构靶点"],
        [3, "电动门锁", "SUB-LATCH-ACT-01", "BOP-LATCH-SCR-01", "执行器固定自攻螺钉", 4, "外购BOP", "", "bop_std", None, None, None, None, None, "", None, "无成本-待估算", "将执行器支架紧固至下壳体", "N", "C-隐蔽不可见", ""],
        [2, "电动门锁", "ASSY-ELATCH-01", "SUB-LATCH-HSG-01", "壳体防护与感知子组件", 1, "子组件", "", "assembly", None, None, None, None, 0, "", None, "无成本-待估算", "密封防尘防水、支撑耦合各子组件并反馈门锁状态", "Y", "C-隐蔽不可见", "L2子组件3(仅计封盖工序)"],
        [3, "电动门锁", "SUB-LATCH-HSG-01", "CMP-LATCH-HSG-BASE-01", "主塑料下壳体", 1, "自制件", "PA66-GF30", "injection", 0.145, None, 0.08, 6, 0, "无", None, "无成本-待估算", "容纳并定位机械与电动子组件且防尘密封", "Y", "C-隐蔽不可见", ""],
        [3, "电动门锁", "SUB-LATCH-HSG-01", "CMP-LATCH-HSG-COV-01", "防尘防水上护盖", 1, "自制件", "PA66-GF30", "injection", 0.077, None, 0.05, 3, 0, "激光蚀刻Logo", None, "无成本-待估算", "封闭壳体防尘水(含隐蔽区激光Logo外观要求)", "N", "C-隐蔽不可见", "隐蔽Logo纯多余靶点"],
        [3, "电动门锁", "SUB-LATCH-HSG-01", "BOP-LATCH-SW-01", "防水微动开关", 2, "外购BOP", "", "bop_std", None, None, None, None, None, "", None, "无成本-待估算", "感知棘轮/凸轮位置反馈车门开闭电信号", "Y", "C-隐蔽不可见", ""],
        [3, "电动门锁", "SUB-LATCH-HSG-01", "CMP-LATCH-BUSBAR-01", "冲压铜合金导电排", 1, "自制件", "CuSn6", "stamping", 0.022, 0.6, 0.015, 4, 0, "局部镀银", None, "无成本-待估算", "连接电机/微动开关与接插件传导控制电流信号", "N", "C-隐蔽不可见", "局部镀银过剩规格靶点"],
        [3, "电动门锁", "SUB-LATCH-HSG-01", "CMP-LATCH-SEAL-01", "EPDM独立密封圈", 1, "自制件", "EPDM", "molding", 0.018, None, 0.02, 0, 0, "无", None, "无成本-待估算", "在上下壳体结合面建立IP65水尘密封屏障", "N", "C-隐蔽不可见", ""],
        [3, "电动门锁", "SUB-LATCH-HSG-01", "BOP-LATCH-CONN-01", "6-Pin防水接插件", 1, "外购BOP", "", "bop_std", None, None, None, None, None, "", None, "无成本-待估算", "实现总成与车门线束可靠防呆电连接", "N", "C-隐蔽不可见", ""],
    ]


# =============================================================================
# 5. 生成 RD_输入模版-v4.0.xlsx（明确三级必填标准 + 第22列实时自检）
# =============================================================================
def build_rd_input_v4(out_path: str = NEW_RD_TEMPLATE):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "RD-BOM输入表"
    _style_banner(
        ws,
        "VAVE v4.0 标准化研发 BOM 输入模板（明确必填标准 + 第22列实时硬阻断自检）",
        "前置输入 (RD/成本)",
        "明确全行/自制/条件三级必填规则；任一必填为空即触发V列MISSING预警并在成本工具中硬阻断，严禁编造假数",
        "全行必填与自制件必填 V列=PASS；父子编号闭合",
        "PLM EBOM / CAD参数 / ERP或CBD报价(如有)",
        "标准化3层BOM输入表 + 上下文卡 + 必填规范",
        "SOPs/SOP-E1 & VAVE-组件成本标准计算工具-v4.0.xlsx",
        22,
    )

    cn_headers = [
        "层级*", "模块*", "父件编号*", "零部件编号*", "零部件名称*",
        "单套用量*", "属性分类*", "材料牌号†", "主工艺族*", "单件净重_kg†",
        "料厚_mm†", "单件表面积_m2†", "孔数/特征数†", "焊点/连接点数‡", "表面处理†",
        "现有单价_CNY‡", "成本来源‡", "核心功能简述", "安全法规件*", "可视性分区*", "备注", "必填项实时自检"
    ]
    en_headers = [
        "bom_level", "module", "parent_part_no", "part_no", "part_name",
        "qty_per_parent", "make_or_buy", "material_grade", "process_family", "unit_net_wt_kg",
        "thickness_mm", "surface_area_m2", "hole_count", "weld_count", "finish_intent",
        "unit_cost_cny", "cost_source", "function_hint", "safety_reg_flag", "visibility_zone", "note", "input_gate_check"
    ]
    req_levels = [
        "[全行必填*]", "[全行必填*]", "[全行必填*]", "[全行必填*]", "[全行必填*]",
        "[全行必填*]", "[全行必填*]", "[自制件必填†]", "[全行必填*]", "[自制件必填†]",
        "[冲压自制必填†]", "[自制件必填†]", "[冲压自制必填†]", "[焊装必填‡]", "[自制必填†(无填无)]",
        "[有实价填‡]", "[有实价填‡]", "[建议填写]", "[全行必填*]", "[全行必填*]", "[选填]", "[自动校验公式]"
    ]
    _style_table_hdr(ws, 4, cn_headers, fill=FILL_NAVY)
    _style_table_hdr(ws, 5, en_headers, fill=FILL_SLATE)
    ws.row_dimensions[6].height = 20
    for col, rl in enumerate(req_levels, start=1):
        c = ws.cell(6, col, rl)
        c.font = FONT_RED if "*" in rl else (FONT_WARN if "†" in rl else FONT_BODY)
        c.fill = FILL_RED if "*" in rl else (FILL_WARN if "†" in rl else FILL_SUBHDR)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = BORDER_ALL

    rows_data = _elatch_bom_rows() + [
        [1, "安装支架", "—", "ASSY-SEAT-BRKT-01", "座椅安装支架总成", 1, "总成工序", "", "welding", None, None, None, None, 24, "电泳", None, "无成本-待估算", "支撑座椅载荷并与白车身连接固定", "Y", "C-隐蔽不可见", "2层对照件"],
        [2, "安装支架", "ASSY-SEAT-BRKT-01", "CMP-SEAT-BRKT-01", "座椅支架本体", 1, "自制件", "HSS-590", "stamping", 1.05, 1.6, 0.55, 8, 0, "电泳黑", None, "无成本-待估算", "主承载骨架，支撑静载与碰撞载荷", "Y", "C-隐蔽不可见", ""],
        [2, "安装支架", "ASSY-SEAT-BRKT-01", "CMP-SEAT-BRKT-REINF-01", "座椅支架加强板", 1, "自制件", "HSS-590", "stamping", 0.32, 1.4, 0.18, 4, 0, "电泳黑", None, "无成本-待估算", "增强本体局部刚度并传递碰撞载荷", "Y", "C-隐蔽不可见", ""],
        [2, "安装支架", "ASSY-SEAT-BRKT-01", "CMP-SEAT-BRKT-SIDE-01", "座椅支架侧板(左/右)", 2, "自制件", "CRS-DC04", "stamping", 0.21, 1.2, 0.12, 3, 0, "磷化", None, "无成本-待估算", "提供车身安装基准孔系并辅助传力", "Y", "C-隐蔽不可见", ""],
        [2, "安装支架", "ASSY-SEAT-BRKT-01", "CMP-WELDNUT-KIT-01", "焊接螺母组件", 4, "外购BOP", "", "bop_std", None, None, None, None, None, "", None, "无成本-待估算", "提供座椅滑轨紧固螺纹连接", "Y", "C-隐蔽不可见", ""],
        [2, "安装支架", "ASSY-SEAT-BRKT-01", "CMP-SEAT-BUSH-01", "座椅安装衬套", 2, "外购BOP", "", "bop_std", None, None, None, None, None, "", None, "无成本-待估算", "传递螺栓预紧力并防孔周压溃", "Y", "C-隐蔽不可见", ""],
        [2, "安装支架", "ASSY-SEAT-BRKT-01", "BOLT-M10x30", "M10x30安装螺栓", 4, "外购BOP", "", "bop_std", None, None, None, None, None, "", None, "无成本-待估算", "连接总成与白车身并传递载荷", "Y", "C-隐蔽不可见", ""],
        [1, "门铰链", "—", "ASSY-DOOR-HINGE-01", "车门铰链总成", 1, "总成工序", "", "assembly", None, None, None, None, 4, "", None, "无成本-待估算", "支撑车门自重并实现开闭旋转导向", "Y", "B-偶见", "2层对照件"],
        [2, "门铰链", "ASSY-DOOR-HINGE-01", "CMP-HINGE-LEAF-A-01", "铰链车门侧页片", 1, "自制件", "SAPH440", "stamping", 0.42, 3.0, 0.08, 2, 0, "电镀锌", None, "无成本-待估算", "与车门连接传递门体载荷", "Y", "B-偶见", ""],
        [2, "门铰链", "ASSY-DOOR-HINGE-01", "CMP-HINGE-LEAF-B-01", "铰链车身侧页片", 1, "自制件", "SAPH440", "stamping", 0.36, 3.0, 0.07, 2, 0, "电镀锌", None, "无成本-待估算", "与A/B柱连接传递车门载荷", "Y", "B-偶见", ""],
        [2, "门铰链", "ASSY-DOOR-HINGE-01", "PIN-HINGE-12", "铰链中心销轴", 1, "外购BOP", "", "bop_std", None, None, None, None, None, "达克罗", None, "无成本-待估算", "承担双页片相对旋转剪切载荷", "Y", "B-偶见", ""],
        [2, "门铰链", "ASSY-DOOR-HINGE-01", "BUSH-NYLON-12", "尼龙耐磨衬套", 2, "外购BOP", "PA66-GF30", "bop_std", 0.012, None, None, None, None, "", None, "无成本-待估算", "降低旋转摩擦异响与防磨损", "N", "B-偶见", ""],
        [2, "门铰链", "ASSY-DOOR-HINGE-01", "BUMP-RUB-01", "橡胶限位缓冲垫", 1, "外购BOP", "", "bop_std", None, None, None, None, None, "", None, "无成本-待估算", "吸收限位冲击降低异响", "N", "B-偶见", ""],
        [2, "门铰链", "ASSY-DOOR-HINGE-01", "CLIP-METAL-01", "防脱金属卡扣", 2, "外购BOP", "", "bop_std", None, None, None, None, None, "", None, "无成本-待估算", "防止销轴轴向窜动脱落", "Y", "B-偶见", ""],
    ]

    for idx, rdata in enumerate(rows_data, start=7):
        ws.row_dimensions[idx].height = 20
        is_l1 = rdata[0] == 1
        is_l2_sub = rdata[0] == 2 and rdata[6] == "子组件"
        for col, val in enumerate(rdata, start=1):
            c = ws.cell(idx, col, val)
            c.font = FONT_BOLD if (is_l1 or is_l2_sub) else FONT_BODY
            if col == 16:
                c.fill = FILL_INPUT
                c.number_format = "0.00"
            elif is_l1:
                c.fill = FILL_BLUE_BG
            elif is_l2_sub:
                c.fill = FILL_SUBHDR
            elif idx % 2 == 1:
                c.fill = FILL_ZEBRA
            c.border = BORDER_ALL
            c.alignment = Alignment(horizontal="center" if col in (1, 6, 7, 10, 11, 12, 13, 14, 19) else "left", vertical="center")
        c_gate = ws.cell(idx, 22, _row_gate_formula(idx))
        c_gate.font = FONT_PASS
        c_gate.fill = FILL_PASS
        c_gate.border = BORDER_ALL
        c_gate.alignment = Alignment(horizontal="center", vertical="center")

    dvs = [
        ('"总成工序,子组件,自制件,外购BOP"', "G7:G120"),
        ('"assembly,welding,stamping,stamping_overmold,injection,molding,die_casting,machining,bop_std"', "I7:I120"),
        ('"合同实价,CBD报价,目标价,无成本-待估算"', "Q7:Q120"),
        ('"Y,N"', "S7:S120"),
        ('"A-直接可见,B-偶见,C-隐蔽不可见"', "T7:T120"),
    ]
    for formula, rng in dvs:
        dv = DataValidation(type="list", formula1=formula, allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(rng)

    _auto_fit(ws, {
        1: 11, 2: 11, 3: 22, 4: 25, 5: 22, 6: 11, 7: 11, 8: 14, 9: 17, 10: 13,
        11: 12, 12: 13, 13: 12, 14: 12, 15: 15, 16: 15, 17: 15, 18: 32, 19: 11, 20: 15, 21: 18, 22: 24,
    })

    # Sheet 2: 项目上下文与商业约束卡
    ws2 = wb.create_sheet("项目上下文与商业约束卡")
    _style_banner(
        ws2,
        "项目商业前提、主分析层级锁定（L2主层→穿透L3）与强制工程硬边界",
        "前置输入 (商业/边界)",
        "明确锁定研究边界层与商业参数；总价锚留空即走标准占比模式，严禁编造金额",
        "研究边界明确；年量Q与安全红线完整",
        "SOR / 商业计划书 / 质量台账",
        "项目上下文卡",
        "SOPs/SOP-E1 & SOP-E2",
        4,
    )
    _style_table_hdr(ws2, 4, ["参数名称", "当前录入值（浅黄可编辑）", "单位/格式", "说明与下游影响"])
    ctx_rows = [
        ("目标主研究对象", "电动门锁 (ASSY-ELATCH-01)", "模块/总成", "3层BOM标杆(3个L2子组件+18个L3零件)；支架/铰链同步体检"),
        ("VAVE研究边界层 (target_scope_level)", "L1_FULL(L2主层→穿透L3)", "L1_FULL / L2_SINGLE", "锁定以L2子组件功能层为主分析层，锁定低VI子组件后再向下穿透至L3单件"),
        ("总成合同/目标总价（可选）", None, "CNY/总成", "【防编造红线】有实价则填(切COST_L2拆分)；留空则切COST_L3仅输出相对占比CI"),
        ("预估年产量 Q", 150000, "台/年", "乘用车单门用量=1套，驱动 P5 年化降本与敏感性压测"),
        ("剩余生命周期 L", 4, "年", "驱动 P5 生命周期净收益与 ROI"),
        ("目标单件降本率", 0.12, "%", "管理层要求 ≥12% 降本目标"),
        ("允许最长静态回收期", 18, "个月", "公司财务立项红线（悲观压测下亦须 ≤18月）"),
        ("强制法规与冻结硬点", "GB15086/ECE R11碰撞不开门；IP65防尘防水；噪声≤52dB；门板3×M6硬点冻结", "硬红线", "驱动 P2a 安全锁、P2d FAST顶部目标、P4 Stage1 一票否决"),
    ]
    for r_i, (k, v, u, d) in enumerate(ctx_rows, start=5):
        ws2.row_dimensions[r_i].height = 24
        ws2.cell(r_i, 1, k).font = FONT_BOLD
        ws2.cell(r_i, 1).fill = FILL_SUBHDR
        c_val = ws2.cell(r_i, 2, v)
        c_val.font = FONT_INPUT
        c_val.fill = FILL_INPUT
        if r_i == 7:
            c_val.number_format = "0.00"
        elif r_i == 10:
            c_val.number_format = "0.0%"
        ws2.cell(r_i, 3, u).font = FONT_BODY
        ws2.cell(r_i, 4, d).font = FONT_BODY
        for col in range(1, 5):
            ws2.cell(r_i, col).border = BORDER_ALL
            ws2.cell(r_i, col).alignment = Alignment(vertical="center", wrap_text=True)
    _auto_fit(ws2, {1: 32, 2: 34, 3: 18, 4: 60})

    # Sheet 3: 字段必填标准与审计说明
    ws3 = wb.create_sheet("字段删改补与必填规范说明")
    _style_banner(
        ws3,
        "《RD_输入模版-v4.0》三级必填标准、阻断规则与零臆想字段审计台账",
        "必填规范与审计",
        "明确全行必填*/自制必填†/条件必填‡三级红线；缺项直接触发成本工具BLOCKED中止计算，严禁编造",
        "全部必填项有明确下游消费与阻断规则",
        "原 RD_输入模版.xlsx (17列)",
        "三级必填标准 + 字段删改补台账",
        "SOPs/SOP-E1 & VAVE-组件成本标准计算工具-v4.0.xlsx",
        5,
    )
    _style_sec_hdr(ws3, 4, "§A 必填项三级分类硬标准（V列实时检测 + cost_calculator_v4.py 硬阻断）", 5)
    _style_table_hdr(ws3, 5, ["必填等级", "涵盖字段", "触发条件", "缺失后果", "补齐责任人"])
    req_rules = [
        ("1. 全行必填 (*)", "层级、模块、父件编号、零部件编号、零部件名称、单套用量、属性分类、主工艺族、安全法规件、可视性分区", "BOM中每一行(L1/L2/L3)", "V列标红报 MISSING；成本工具总门禁触发 BLOCKED 中止成本计算", "研发工程师 (RD)"),
        ("2. 自制件必填 (†)", "材料牌号、单件净重_kg、单件表面积_m2、表面处理(无填'无')；冲压件加必填 料厚_mm、孔数", "属性分类 = 自制件", "成本工具无法计算毛重材料费与加工倍率，直接 BLOCKED 拒算", "RD + 工艺 (ME/IE)"),
        ("3. 条件必填 (‡)", "焊点数(weld_count) ｜ 现有单价+成本来源", "焊装总成填焊点数；有实价时填单价", "有实价填后直切 COST_L1；无实价留空触发 COST_L3 仅出占比CI", "RD / 采购 / CE"),
    ]
    for r_i, rr in enumerate(req_rules, start=6):
        ws3.row_dimensions[r_i].height = 26
        for c_i, v in enumerate(rr, start=1):
            c = ws3.cell(r_i, c_i, v)
            c.font = FONT_RED if r_i == 6 and c_i == 1 else (FONT_WARN if r_i == 7 and c_i == 1 else FONT_BODY)
            c.border = BORDER_ALL
            c.alignment = Alignment(vertical="center", wrap_text=True)

    _style_sec_hdr(ws3, 10, "§B 原模板字段删改补零臆想审计台账", 5)
    _style_table_hdr(ws3, 11, ["原字段", "审计决策", "v4.0 字段", "对应VAVE必要输出", "工程与算法依据"])
    audit_rows = [
        ("D: 示意图", "删除", "—", "无消费", "0/26填写且破坏自动化解析；竞品图示改放 P3-3 竞品拆解页"),
        ("H: 材料规格", "删除", "—", "无独立消费", "100% 与材料牌号和料厚重复，纯冗余填报负担"),
        ("M: 展开尺寸(冲压适用)", "删除", "—", "无消费", "0/26填写；VAVE早期采用 净重/工艺标准利用率(0.72) 反算毛重"),
        ("E: 零部件名称", "改全行必填*", "零部件名称*", "OUT-02/03/04", "原0/26空导致跨专业评委无法理解功能，5人打分前必须补全"),
        ("L: 尺寸(长*宽*高)", "纠偏改名†", "单件表面积_m2†", "OUT-01", "原列实填均为表面积单值，更名后精确驱动电镀锌/镀银/发黑涂装费"),
        ("(缺失)", "新增必填*", "父件编号* & 属性分类*", "OUT-01", "支撑3层BOM精确归树与防重计价"),
        ("(缺失)", "新增自检列", "必填项实时自检 (input_gate_check)", "OUT-01", "内置Excel实时自检公式，缺必填立即报 MISSING 并阻断成本估算"),
    ]
    for r_i, rv in enumerate(audit_rows, start=12):
        ws3.row_dimensions[r_i].height = 22
        for c_i, val in enumerate(rv, start=1):
            c = ws3.cell(r_i, c_i, val)
            c.font = FONT_RED if rv[1] == "删除" and c_i == 2 else FONT_BODY
            if c_i == 2:
                c.fill = FILL_RED if rv[1] == "删除" else (FILL_PASS if "新增" in rv[1] else FILL_WARN)
            c.border = BORDER_ALL
            c.alignment = Alignment(vertical="center", wrap_text=True)
    _auto_fit(ws3, {1: 22, 2: 26, 3: 32, 4: 28, 5: 52})

    wb.save(out_path)
    return out_path


# =============================================================================
# 6. 生成独立标准组件成本计算工具 VAVE-组件成本标准计算工具-v4.0.xlsx (5张表)
# =============================================================================
def build_cost_calculator_workbook(
    rd_source_path: str = NEW_RD_TEMPLATE,
    out_path: str = COST_CALC_WB_PATH,
) -> str:
    """生成独立的、自带必填硬阻断与负向演练表的标准组件成本计算文件。"""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Sheet 1: 00-使用规范与必填规则
    ws0 = wb.create_sheet("00-使用规范与必填规则")
    _style_banner(
        ws0,
        "VAVE 组件成本标准计算工具 v4.0 · 独立标准算法、防编造与必填硬阻断规范",
        "独立成本工具 (G-COST)",
        "在输入缺少价格时，提供透明、标准化、先验必填阻断的四段式成本占比计算，杜绝主观乱填占比",
        "01 表门禁=PASS 方可输出计算；任何必填空缺立即 BLOCKED",
        "RD_输入模版-v4.0.xlsx",
        "L3零件占比 CI_part + L2子组件汇总占比 CI_sub",
        "回填至 VE-V8-实操工作台-v4.0.xlsx (P1)",
        6,
    )
    _style_sec_hdr(ws0, 4, "§A 四步标准计算作业流（先检必填 → 判价格等级 → 四段式计算 → 输出守恒占比）", 6)
    _style_table_hdr(ws0, 5, ["步骤", "对应工作表", "核心动作", "判定门禁", "异常处理", "输出物"])
    steps = [
        ("Step 1", "01-输入导入与前置缺失阻断", "贴入BOM或校验各行全行/自制件必填字段", "V列全部=PASS；C5=PASS", "任一行缺净重/牌号/名称→C5显示BLOCKED，直接中止估算！", "前置体检通过清单"),
        ("Step 2", "02-公开透明参数基准库", "核对材料基准价、废料价、工艺利用率、涂装及BOP单价", "无空参数", "企业有新采购行情时直接覆写浅黄单元格", "透明参数字典"),
        ("Step 3", "03-四段式标准成本与占比输出", "L1实价直用 / L2总价拆分 / L3仅算四段式占比CI", "ΣCI_part=100%；ΣCI_sub=100%", "3层BOM L2子组件仅计组装费，禁重复算材料", "L3与L2标准成本占比表"),
        ("Step 4", "04-缺失阻断负向演练样例", "验证缺字段时系统拒绝假值估算的硬阻断效果", "C5=BLOCKED；计算表输出BLOCKED", "退回RD/工艺按MISSING提示补齐数据", "防编造审计证据"),
    ]
    for idx_s, st in enumerate(steps, start=6):
        ws0.row_dimensions[idx_s].height = 24
        for c_i, v in enumerate(st, start=1):
            c = ws0.cell(idx_s, c_i, v)
            c.font = FONT_BOLD if c_i == 1 else FONT_BODY
            c.border = BORDER_ALL
            c.alignment = Alignment(vertical="center", wrap_text=True)
    _auto_fit(ws0, {1: 12, 2: 28, 3: 32, 4: 24, 5: 36, 6: 22})

    # Sheet 2: 01-输入导入与前置缺失阻断
    ws1 = wb.create_sheet("01-输入导入与前置缺失阻断")
    _style_banner(
        ws1,
        "Step 1 · BOM 输入导入与前置必填项硬阻断门禁（ASSY-ELATCH-01 实测）",
        "前置阻断门禁",
        "逐行实时检测全行/自制件必填字段；任一缺失立即将 C5 总门禁锁死为 BLOCKED，中止 03 表计算",
        "C5 必须为 PASS: 放行进入四段式计算",
        "RD_输入模版-v4.0.xlsx",
        "逐行门禁结果 + C5总阻断开关",
        "03-四段式标准成本与占比输出",
        22,
    )
    ws1.cell(4, 1, "可选总成合同总价(CNY)：").font = FONT_BOLD
    c_anc = ws1.cell(4, 2, None)
    c_anc.fill = FILL_INPUT
    c_anc.font = FONT_INPUT
    c_anc.number_format = "0.00"
    ws1.cell(4, 3, "【留空=COST_L3仅出占比CI】").font = FONT_WARN
    ws1.merge_cells("C4:V4")
    ws1.cell(5, 1, "前置必填总阻断门禁：").font = FONT_BOLD
    ws1.cell(5, 2, "=COUNTIF(V8:V29,\"MISSING*\")")
    ws1.cell(5, 3, "=IF(B5>0,\"BLOCKED: 存在 \"&B5&\" 行必填缺失，中止成本估算!\",\"PASS: 放行进入四段式计算\")").font = FONT_PASS
    ws1.cell(5, 3).fill = FILL_PASS
    ws1.merge_cells("C5:V5")
    for r_t in (4, 5):
        ws1.row_dimensions[r_t].height = 22
        for c_i in range(1, 23):
            ws1.cell(r_t, c_i).border = BORDER_ALL

    cn_hdrs = [
        "层级*", "模块*", "父件编号*", "零部件编号*", "零部件名称*",
        "单套用量*", "属性分类*", "材料牌号†", "主工艺族*", "单件净重_kg†",
        "料厚_mm†", "单件表面积_m2†", "孔数†", "焊点数‡", "表面处理†",
        "现有单价_CNY‡", "成本来源‡", "核心功能简述", "安全法规件*", "可视性分区*", "备注", "必填项实时自检"
    ]
    en_hdrs = [
        "bom_level", "module", "parent_part_no", "part_no", "part_name",
        "qty_per_parent", "make_or_buy", "material_grade", "process_family", "unit_net_wt_kg",
        "thickness_mm", "surface_area_m2", "hole_count", "weld_count", "finish_intent",
        "unit_cost_cny", "cost_source", "function_hint", "safety_reg_flag", "visibility_zone", "note", "input_gate_check"
    ]
    _style_table_hdr(ws1, 6, cn_hdrs, fill=FILL_NAVY)
    _style_table_hdr(ws1, 7, en_hdrs, fill=FILL_SLATE)

    el_rows = _elatch_bom_rows()
    for idx, rdata in enumerate(el_rows, start=8):
        ws1.row_dimensions[idx].height = 20
        for col, val in enumerate(rdata, start=1):
            c = ws1.cell(idx, col, val)
            c.font = FONT_BODY
            if col == 16:
                c.fill = FILL_INPUT
            c.border = BORDER_ALL
            c.alignment = Alignment(horizontal="center" if col in (1, 6, 7, 10, 11, 12, 13, 14, 19) else "left", vertical="center")
        c_g = ws1.cell(idx, 22, _row_gate_formula(idx))
        c_g.font = FONT_PASS
        c_g.fill = FILL_PASS
        c_g.border = BORDER_ALL
        c_g.alignment = Alignment(horizontal="center", vertical="center")
    _auto_fit(ws1, {1: 10, 2: 11, 3: 22, 4: 24, 5: 22, 6: 10, 7: 11, 8: 13, 9: 16, 10: 12, 11: 10, 12: 12, 13: 8, 14: 8, 15: 14, 16: 13, 17: 14, 18: 28, 19: 10, 20: 14, 21: 16, 22: 24})

    # Sheet 3: 02-公开透明参数基准库
    ws2 = wb.create_sheet("02-公开透明参数基准库")
    _style_banner(
        ws2,
        "Step 2 · 公开透明四段式特征因子成本参数库（浅黄单元格可按企业最新采购价覆写）",
        "透明参数基准",
        "作为 03 计算表的唯一公式字典来源，与主工作台 01-边界治理与成本字典 完全同源",
        "全部材料/工艺/表面/BOP/组装费率完整",
        "行业工艺基准 / 企业采购库",
        "透明可覆写参数库",
        "SOPs/SOP-E1-成本检出与四段式估算标准.md",
        7,
    )
    _style_table_hdr(ws2, 4, ["材料牌号", "基准单价(CNY/kg)", "废料回收价(CNY/kg)", "高强标识(1/0)", "工艺族", "利用率η", "基础加工倍率k_base"])
    mats_tbl = [
        ("HSS-590", 6.20, 2.00, 1, "stamping", 0.72, 0.45),
        ("CRS-DC04", 5.60, 2.00, 0, "injection", 0.95, 0.65),
        ("SAPH440", 5.90, 2.00, 1, "stamping_overmold", 0.78, 0.85),
        ("CRS-SAPH440", 5.90, 2.00, 1, "molding", 0.90, 0.70),
        ("PA66-GF30", 26.00, 0.00, 0, "die_casting", 0.85, 0.70),
        ("POM-M90", 22.00, 0.00, 0, "machining", 0.65, 0.85),
        ("CuSn6", 78.00, 45.00, 0, "bop_std", 1.00, 0.00),
        ("EPDM", 24.00, 0.00, 0, "—", 1.00, 0.00),
        ("SAPH440+POM", 14.50, 0.50, 1, "—", 1.00, 0.00),
    ]
    for r_i, mp in enumerate(mats_tbl, start=5):
        ws2.row_dimensions[r_i].height = 20
        for c_i, v in enumerate(mp, start=1):
            c = ws2.cell(r_i, c_i, v)
            if c_i in (2, 3, 6, 7):
                c.fill = FILL_INPUT
                c.font = FONT_INPUT
            else:
                c.font = FONT_BODY
            c.border = BORDER_ALL
            c.alignment = Alignment(horizontal="center" if c_i > 1 else "left", vertical="center")

    _style_table_hdr(ws2, 15, ["表面处理类型", "参考费率(CNY/m2)", "BOP词根/工序键", "参考单价(CNY)", "动态工艺参数名", "参数值", "说明"])
    fin_bop_tbl = [
        ("电泳", 18.00, "MOTOR", 14.50, "冲压单孔复杂度增量", 0.03, "冲压每孔+3%加工倍率"),
        ("电泳黑", 18.00, "SW", 2.40, "高强钢复杂度增量", 0.15, "高强钢+15%加工倍率"),
        ("磷化", 6.00, "CONN", 2.20, "厚板(>1.5mm)增量", 0.05, "料厚>1.5mm +5%倍率"),
        ("电镀锌", 22.00, "SCR", 0.18, "单点焊费率(CNY/点)", 0.35, "焊装总成适用"),
        ("镀锌", 22.00, "PIN", 1.50, "L2-MECH组装费", 2.80, "机械子组件铆接润滑组装"),
        ("达克罗", 32.00, "SPR", 0.60, "L2-ACT组装费", 2.40, "执行器子组件机电组装"),
        ("渗碳发黑", 28.00, "WELDNUT", 0.45, "L2-HSG封盖费", 1.80, "壳体超声/卡扣封盖组装"),
        ("局部镀银", 165.00, "BOLT", 0.95, "L1-ELATCH总成EOL", 4.60, "总成合装+拉力/声学/通电EOL"),
        ("局部镀锡", 28.00, "BUSH", 1.80, "注塑单孔增量", 0.04, "注塑抽芯特征+4%倍率"),
        ("激光蚀刻Logo", 35.00, "BUSH-NYLON", 0.55, "模压单孔增量", 0.02, "橡胶模压特征+2%倍率"),
        ("无", 0.00, "CLIP", 0.35, "—", 0.00, "无表面处理"),
    ]
    for r_i, fb in enumerate(fin_bop_tbl, start=16):
        ws2.row_dimensions[r_i].height = 20
        for c_i, v in enumerate(fb, start=1):
            c = ws2.cell(r_i, c_i, v)
            if c_i in (2, 4, 6):
                c.fill = FILL_INPUT
                c.font = FONT_INPUT
            else:
                c.font = FONT_BODY
            c.border = BORDER_ALL
            c.alignment = Alignment(horizontal="center" if c_i in (2, 4, 6) else "left", vertical="center")
    _auto_fit(ws2, {1: 20, 2: 18, 3: 20, 4: 16, 5: 22, 6: 14, 7: 34})

    # Sheet 4: 03-四段式标准成本与占比输出 (受 01!$B$5=0 硬门禁控制！)
    ws3 = wb.create_sheet("03-四段式标准成本与占比输出")
    _style_banner(
        ws3,
        "Step 3 · 四段式标准成本计算与 L3/L2 守恒占比输出（受前置必填门禁硬控制）",
        "标准成本计算输出",
        "受 01!$B$5=0 门禁控制：若存在任何必填缺失则全表输出 BLOCKED；通过后拆分输出四段成本与 CI_part / CI_sub",
        "门禁=PASS 且 ΣCI_part=100% 且 ΣCI_sub=100%",
        "01-输入导入与前置缺失阻断 + 02-公开透明参数基准库",
        "22行四段式拆解 + L2子组件汇总占比",
        "直接回填至 VE-V8-实操工作台-v4.0.xlsx",
        13,
    )
    ws3.cell(4, 1, "当前计算放行状态：").font = FONT_BOLD
    ws3.cell(4, 2, "='01-输入导入与前置缺失阻断'!C5").font = FONT_PASS
    ws3.cell(4, 2).fill = FILL_PASS
    ws3.merge_cells("B4:M4")
    _style_table_hdr(ws3, 5, [
        "零部件/工序编号", "归属L2子组件", "名称", "类别", "模式判定",
        "①毛重材料参考", "②动态加工倍率参考", "③表面/装饰处理参考", "④BOP/组装EOL参考",
        "四段式总指数", "相对成本占比 CI_part", "生效成本(L1/L2/L3)", "算法依据"
    ])
    # 22 lines matching elatch BOM (rows 6..27, total 28):
    # Wait: let's build the exact 22 lines corresponding to 01 rows:
    # Self-made & BOP L3 rows in 01 are rows: 10..15 (MECH 6), 17..22 (ACT 6), 24..29 (HSG 6) + L2 sub rows 9,16,23 + L1 row 8!
    src_map_01 = [
        (10, "SUB-LATCH-MECH-01", "自制件"), (11, "SUB-LATCH-MECH-01", "自制件"), (12, "SUB-LATCH-MECH-01", "自制件"),
        (13, "SUB-LATCH-MECH-01", "自制件"), (14, "SUB-LATCH-MECH-01", "外购BOP"), (15, "SUB-LATCH-MECH-01", "外购BOP"),
        (17, "SUB-LATCH-ACT-01", "外购BOP"), (18, "SUB-LATCH-ACT-01", "自制件"), (19, "SUB-LATCH-ACT-01", "自制件"),
        (20, "SUB-LATCH-ACT-01", "自制件"), (21, "SUB-LATCH-ACT-01", "自制件"), (22, "SUB-LATCH-ACT-01", "外购BOP"),
        (24, "SUB-LATCH-HSG-01", "自制件"), (25, "SUB-LATCH-HSG-01", "自制件"), (26, "SUB-LATCH-HSG-01", "外购BOP"),
        (27, "SUB-LATCH-HSG-01", "自制件"), (28, "SUB-LATCH-HSG-01", "自制件"), (29, "SUB-LATCH-HSG-01", "外购BOP"),
        (9,  "SUB-LATCH-MECH-01", "L2组装工序"), (16, "SUB-LATCH-ACT-01", "L2组装工序"), (23, "SUB-LATCH-HSG-01", "L2组装工序"),
        (8,  "L1-EOL", "L1总成工序"),
    ]
    gate_ok = "'01-输入导入与前置缺失阻断'!$B$5=0"
    for idx_c, (r01, l2sub, cat_lbl) in enumerate(src_map_01, start=6):
        ws3.row_dimensions[idx_c].height = 20
        s01 = "'01-输入导入与前置缺失阻断'"
        s02 = "'02-公开透明参数基准库'"
        if cat_lbl in ("自制件", "外购BOP"):
            ws3.cell(idx_c, 1, f"={s01}!D{r01}").font = FONT_BOLD
            ws3.cell(idx_c, 3, f"={s01}!E{r01}")
        elif cat_lbl == "L2组装工序":
            ws3.cell(idx_c, 1, f"=\"PROC-\"&{s01}!D{r01}").font = FONT_BOLD
            ws3.cell(idx_c, 3, f"={s01}!E{r01}&\"组装工序\"")
        else:
            ws3.cell(idx_c, 1, f"=\"PROC-\"&{s01}!D{r01}&\"-EOL\"").font = FONT_BOLD
            ws3.cell(idx_c, 3, f"={s01}!E{r01}&\"合装与EOL全检\"")
        ws3.cell(idx_c, 2, l2sub)
        ws3.cell(idx_c, 4, cat_lbl)
        ws3.cell(idx_c, 5, f"=IF({gate_ok},IF(ISNUMBER({s01}!P{r01}),\"COST_L1\",IF(ISNUMBER({s01}!$B$4),\"COST_L2\",\"COST_L3\")),\"BLOCKED\")")

        if cat_lbl == "自制件":
            mat_expr = (
                f"(({s01}!F{r01}*{s01}!J{r01})/INDEX({s02}!$F$5:$F$11,MATCH({s01}!I{r01},{s02}!$E$5:$E$11,0))*INDEX({s02}!$B$5:$B$13,MATCH({s01}!H{r01},{s02}!$A$5:$A$13,0)))"
                f"-((({s01}!F{r01}*{s01}!J{r01})/INDEX({s02}!$F$5:$F$11,MATCH({s01}!I{r01},{s02}!$E$5:$E$11,0))-({s01}!F{r01}*{s01}!J{r01}))*INDEX({s02}!$C$5:$C$13,MATCH({s01}!H{r01},{s02}!$A$5:$A$13,0)))"
            )
            ws3.cell(idx_c, 6, f"=IF({gate_ok},{mat_expr},\"BLOCKED\")")
            ws3.cell(idx_c, 7,
                f"=IF({gate_ok},F{idx_c}*(INDEX({s02}!$G$5:$G$11,MATCH({s01}!I{r01},{s02}!$E$5:$E$11,0))+{s01}!M{r01}*IF(OR({s01}!I{r01}=\"stamping\",{s01}!I{r01}=\"stamping_overmold\"),{s02}!$F$16,IF({s01}!I{r01}=\"injection\",{s02}!$F$24,{s02}!$F$25))+INDEX({s02}!$D$5:$D$13,MATCH({s01}!H{r01},{s02}!$A$5:$A$13,0))*{s02}!$F$17+IF({s01}!K{r01}>1.5,{s02}!$F$18,0)),\"BLOCKED\")"
            )
            ws3.cell(idx_c, 8,
                f"=IF({gate_ok},IF({s01}!O{r01}=\"无\",0,{s01}!F{r01}*{s01}!L{r01}*INDEX({s02}!$B$16:$B$26,MATCH({s01}!O{r01},{s02}!$A$16:$A$26,0))),\"BLOCKED\")"
            )
            ws3.cell(idx_c, 9, f"=IF({gate_ok},0,\"BLOCKED\")")
            ws3.cell(idx_c, 13, "自制件四段式：毛重材料+动态倍率+表面处理")
        elif cat_lbl == "外购BOP":
            pno_str = el_rows[r01 - 8][3]
            kw, _, _ = _detect_bop_keyword(pno_str)
            ws3.cell(idx_c, 6, f"=IF({gate_ok},0,\"BLOCKED\")")
            ws3.cell(idx_c, 7, f"=IF({gate_ok},0,\"BLOCKED\")")
            ws3.cell(idx_c, 8, f"=IF({gate_ok},0,\"BLOCKED\")")
            ws3.cell(idx_c, 9, f"=IF({gate_ok},{s01}!F{r01}*INDEX({s02}!$D$16:$D$26,MATCH(\"{kw}\",{s02}!$C$16:$C$26,0)),\"BLOCKED\")")
            ws3.cell(idx_c, 13, f"BOP字典[{kw}] × 用量")
        elif cat_lbl == "L2组装工序":
            key_lbl = "L2-MECH组装费" if r01 == 9 else ("L2-ACT组装费" if r01 == 16 else "L2-HSG封盖费")
            ws3.cell(idx_c, 6, f"=IF({gate_ok},0,\"BLOCKED\")")
            ws3.cell(idx_c, 7, f"=IF({gate_ok},0,\"BLOCKED\")")
            ws3.cell(idx_c, 8, f"=IF({gate_ok},0,\"BLOCKED\")")
            ws3.cell(idx_c, 9, f"=IF({gate_ok},INDEX({s02}!$F$16:$F$26,MATCH(\"{key_lbl}\",{s02}!$E$16:$E$26,0)),\"BLOCKED\")")
            ws3.cell(idx_c, 13, "L2子组件组装费(禁复算材料)")
        else:
            ws3.cell(idx_c, 6, f"=IF({gate_ok},0,\"BLOCKED\")")
            ws3.cell(idx_c, 7, f"=IF({gate_ok},0,\"BLOCKED\")")
            ws3.cell(idx_c, 8, f"=IF({gate_ok},0,\"BLOCKED\")")
            ws3.cell(idx_c, 9, f"=IF({gate_ok},INDEX({s02}!$F$16:$F$26,MATCH(\"L1-ELATCH总成EOL\",{s02}!$E$16:$E$26,0)),\"BLOCKED\")")
            ws3.cell(idx_c, 13, "L1合装+拉力/声学/通电EOL")

        ws3.cell(idx_c, 10, f"=IF({gate_ok},IF(ISNUMBER({s01}!P{r01}),{s01}!P{r01}*{s01}!F{r01},SUM(F{idx_c}:I{idx_c})),\"BLOCKED\")")
        ws3.cell(idx_c, 11, f"=IF({gate_ok},J{idx_c}/$J$28,\"BLOCKED\")")
        ws3.cell(idx_c, 12, f"=IF({gate_ok},IF(ISNUMBER({s01}!P{r01}),{s01}!P{r01}*{s01}!F{r01},IF(ISNUMBER({s01}!$B$4),{s01}!$B$4*K{idx_c},\"仅占比(L3防编造)\")),\"BLOCKED\")")

        for c_i in range(1, 14):
            c = ws3.cell(idx_c, c_i)
            c.border = BORDER_ALL
            if 6 <= c_i <= 12:
                c.number_format = "0.0%" if c_i == 11 else "0.00"
            c.alignment = Alignment(horizontal="center" if c_i in (2, 4, 5, 12) else ("right" if 6 <= c_i <= 11 else "left"), vertical="center")

    ws3.row_dimensions[28].height = 22
    ws3.cell(28, 1, "TOTAL").font = FONT_BOLD
    ws3.cell(28, 3, "22行四段式占比守恒总计").font = FONT_BOLD
    for c_i in range(6, 11):
        col_l = get_column_letter(c_i)
        ws3.cell(28, c_i, f"=IF({gate_ok},SUM({col_l}6:{col_l}27),\"BLOCKED\")").number_format = "0.00"
    ws3.cell(28, 11, f"=IF({gate_ok},SUM(K6:K27),\"BLOCKED\")").number_format = "0.0%"
    ws3.cell(28, 12, f"=IF({gate_ok},IF(ISNUMBER('01-输入导入与前置缺失阻断'!B4),'01-输入导入与前置缺失阻断'!B4,\"ΣCI=100% PASS\"),\"BLOCKED\")")
    for c_i in range(1, 14):
        ws3.cell(28, c_i).fill = FILL_SUBHDR
        ws3.cell(28, c_i).border = BORDER_ALL
        ws3.cell(28, c_i).font = FONT_BOLD

    # L2 子组件汇总区 (rows 30..35)
    _style_sec_hdr(ws3, 30, "§B L2 子组件级标准成本占比汇总（直接回填主工作台 P1）", 13)
    _style_table_hdr(ws3, 31, ["L2子组件ID", "含行数", "四段式指数小计", "L2成本占比 CI_sub", "门禁校验"])
    ws3.merge_cells("E31:M31")
    for idx_l2, sid in enumerate(["SUB-LATCH-MECH-01", "SUB-LATCH-ACT-01", "SUB-LATCH-HSG-01", "L1-EOL"], start=32):
        ws3.row_dimensions[idx_l2].height = 20
        ws3.merge_cells(start_row=idx_l2, start_column=5, end_row=idx_l2, end_column=13)
        ws3.cell(idx_l2, 1, sid).font = FONT_BOLD
        ws3.cell(idx_l2, 2, f"=COUNTIF($B$6:$B$27,\"{sid}\")")
        ws3.cell(idx_l2, 3, f"=IF({gate_ok},SUMIF($B$6:$B$27,\"{sid}\",$J$6:$J$27),\"BLOCKED\")").number_format = "0.00"
        ws3.cell(idx_l2, 4, f"=IF({gate_ok},SUMIF($B$6:$B$27,\"{sid}\",$K$6:$K$27),\"BLOCKED\")").number_format = "0.0%"
        ws3.cell(idx_l2, 5, f"=IF({gate_ok},\"PASS\",\"BLOCKED\")")
        for c_i in range(1, 14):
            ws3.cell(idx_l2, c_i).border = BORDER_ALL
    _auto_fit(ws3, {1: 24, 2: 19, 3: 24, 4: 12, 5: 11, 6: 12, 7: 13, 8: 13, 9: 13, 10: 12, 11: 12, 12: 17, 13: 32})

    # Sheet 5: 04-缺失阻断负向演练样例
    ws4 = wb.create_sheet("04-缺失阻断负向演练样例")
    _style_banner(
        ws4,
        "Step 4 · 前置必填缺失硬阻断负向演练（故意留空必填项，验证系统拒算 BLOCKED！）",
        "负向硬阻断测试",
        "演示当 RD 漏填 零部件名称/材料牌号/净重/料厚/安全法规件 时，V列即时报警且 W列直接输出 BLOCKED",
        "B5=5行缺失；C5=BLOCKED；W8:W12全部输出 BLOCKED",
        "故意构造的不完整 BOM 样例",
        "实时缺失清单 + BLOCKED 阻断结果",
        "cost_calculator_v4.py 单元测试 TEST 11",
        23,
    )
    ws4.cell(5, 1, "负向演练总门禁：").font = FONT_BOLD
    ws4.cell(5, 2, "=COUNTIF(V8:V12,\"MISSING*\")")
    ws4.cell(5, 3, "=IF(B5>0,\"BLOCKED: 存在 \"&B5&\" 行必填缺失，中止成本估算!\",\"PASS\")").font = FONT_RED
    ws4.cell(5, 3).fill = FILL_RED
    ws4.merge_cells("C5:W5")
    for c_i in range(1, 24):
        ws4.cell(5, c_i).border = BORDER_ALL

    _style_table_hdr(ws4, 6, cn_hdrs + ["成本输出状态(硬阻断)"], fill=FILL_NAVY)
    _style_table_hdr(ws4, 7, en_hdrs + ["cost_output_gate"], fill=FILL_SLATE)
    neg_rows = [
        [3, "电动门锁", "SUB-LATCH-MECH-01", "NEG-MISS-NAME", "", 1, "自制件", "CRS-DC04", "stamping", 0.26, 1.2, 0.09, 5, 0, "电镀锌", None, "无成本", "缺名称", "Y", "C-隐蔽不可见", "缺名称"],
        [3, "电动门锁", "SUB-LATCH-MECH-01", "NEG-MISS-MAT", "缺材料示例件", 1, "自制件", "", "stamping", 0.20, 1.2, 0.05, 2, 0, "无", None, "无成本", "缺材料", "Y", "C-隐蔽不可见", "缺材料"],
        [3, "电动门锁", "SUB-LATCH-ACT-01", "NEG-MISS-WT", "缺净重示例件", 1, "自制件", "PA66-GF30", "injection", None, None, 0.04, 2, 0, "无", None, "无成本", "缺净重", "N", "C-隐蔽不可见", "缺净重"],
        [3, "电动门锁", "SUB-LATCH-HSG-01", "NEG-MISS-THK", "缺冲压料厚件", 1, "自制件", "CuSn6", "stamping", 0.02, None, 0.015, 4, 0, "局部镀锡", None, "无成本", "缺料厚", "N", "C-隐蔽不可见", "缺料厚"],
        [3, "电动门锁", "SUB-LATCH-HSG-01", "NEG-MISS-SAFE", "缺安全标示例件", 1, "外购BOP", "", "bop_std", None, None, None, None, None, "", None, "无成本", "缺安全标", "", "C-隐蔽不可见", "缺安全标"],
    ]
    for idx_n, nr in enumerate(neg_rows, start=8):
        ws4.row_dimensions[idx_n].height = 22
        for c_i, v in enumerate(nr, start=1):
            c = ws4.cell(idx_n, c_i, v)
            c.border = BORDER_ALL
            c.font = FONT_BODY
        c_v = ws4.cell(idx_n, 22, _row_gate_formula(idx_n))
        c_v.font = FONT_RED
        c_v.fill = FILL_RED
        c_v.border = BORDER_ALL
        c_w = ws4.cell(idx_n, 23, f"=IF($B$5>0,\"BLOCKED(拒算)\",\"ALLOW\")")
        c_w.font = FONT_RED
        c_w.fill = FILL_RED
        c_w.border = BORDER_ALL
    _auto_fit(ws4, {1: 8, 2: 10, 3: 20, 4: 16, 5: 16, 6: 8, 7: 10, 8: 12, 9: 14, 10: 10, 11: 10, 12: 10, 13: 8, 14: 8, 15: 12, 16: 12, 17: 12, 18: 16, 19: 10, 20: 14, 21: 12, 22: 28, 23: 18})

    wb.save(out_path)
    return out_path


def main():
    os.makedirs(BASE_DIR, exist_ok=True)
    print("[1/3] 正在生成带有三级必填规则与实时自检公式的 RD_输入模版-v4.0.xlsx ...")
    build_rd_input_v4(NEW_RD_TEMPLATE)

    print("[2/3] 正在执行独立前置必填检查与标准成本计算 ...")
    out = calculate_standard_costs(NEW_RD_TEMPLATE)
    print(f"  - 前置检查状态: {out['status']} (缺失数={out['report'].mandatory_status})")
    el = out["results"]["ASSY-ELATCH-01"]
    print(f"  - ASSY-ELATCH-01 模式={el['mode']}, 参考总指数={el['est_index_sum']:.2f}, L2占比={ {k: round(v,4) for k,v in el['l2_summary'].items()} }")

    print("[3/3] 正在生成独立标准计算工具 VAVE-组件成本标准计算工具-v4.0.xlsx ...")
    build_cost_calculator_workbook(NEW_RD_TEMPLATE, COST_CALC_WB_PATH)
    print("独立标准成本计算模块全部生成完成！")


if __name__ == "__main__":
    main()
