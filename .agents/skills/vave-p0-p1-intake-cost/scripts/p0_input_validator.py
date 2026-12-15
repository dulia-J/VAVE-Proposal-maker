# -*- coding: utf-8 -*-
"""
P0 输入校验器与前置硬阻断引擎（零静默填假值 / 零未知字典兜底）。
- 解析 RD_输入模版-v4.0.xlsx（RD-BOM输入表 + 项目上下文与商业约束卡）
- 校验三级必填规则（* 全行 / † 自制 / ‡ 条件）、上下文卡必填、BOM 树拓扑与枚举、43行成本字典命中
- 任一必要字段缺失或异常时立即中止，输出《缺失数据明细与补充清单》（missing_data_checklist.md）并返回退出码 2
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
from datetime import datetime, timezone
from typing import Any, Dict, List, Optional, Tuple

import openpyxl

QA_SCRIPT_DIR = os.path.abspath(
    os.path.join(os.path.dirname(__file__), "..", "..", "vave-qa-gatekeeper", "scripts")
)
if QA_SCRIPT_DIR not in sys.path:
    sys.path.insert(0, QA_SCRIPT_DIR)
from contamination_guard import compute_file_sha256, verify_run_path_isolation

# =============================================================================
# 统一跨品类四段式成本基准字典（对齐 VE-V8-实操工作台 & NHTSA DOT HS 811 666，零静默兜底）
# =============================================================================
COST_DICT: Dict[str, Any] = {
    "materials": {
        "HSS-590": (6.20, 2.00, 1),
        "CRS-DC04": (5.60, 2.00, 0),
        "SAPH440": (5.90, 2.00, 1),
        "CRS-SAPH440": (5.90, 2.00, 1),
        "PA66-GF30": (26.00, 0.00, 0),
        "POM-M90": (22.00, 0.00, 0),
        "CuSn6": (78.00, 45.00, 0),
        "EPDM": (24.00, 0.00, 0),
        "SAPH440+POM": (14.50, 0.50, 1),
        # NHTSA DOT HS 811 666 (Sec.9.5.2 Fig.406 p.373 / Sec.9.5.3 p.371 / Sec.9.5.4 p.372, 2010 USD * 6.7695)
        "Mild 140/270": (6.30, 2.00, 0),
        "BH 280/400": (6.77, 2.00, 0),
        "HSLA 350/450": (7.78, 2.00, 1),
        "DP 350/600": (8.06, 2.00, 1),
        "DP 500/800": (8.39, 2.00, 1),
        "DP 700/1000": (8.87, 2.00, 1),
        "Cast Iron": (10.15, 2.00, 0),
        "Al-6061": (17.33, 9.50, 0),
        "Al-A356": (18.50, 9.50, 0),
        "Al-ADC12": (18.00, 9.00, 0),
        "Mg-AM60B": (33.71, 14.00, 0),
        "Mg-AZ91D": (33.71, 14.00, 0),
        # 通用高分子/复材/线束导体行业基准 (CNY/kg, 废料回收按行业通用估值)
        "PP": (11.50, 0.00, 0),
        "PP-TD20": (13.50, 0.00, 0),
        "ABS": (15.00, 0.00, 0),
        "PC-ABS": (22.50, 0.00, 0),
        "PBT-GF30": (24.00, 0.00, 0),
        "Cu-Wire": (68.00, 48.00, 0),
        "Al-Wire": (24.00, 12.00, 0),
        "PU-Foam": (20.00, 0.00, 0),
        "Glass-Fiber-SMC": (28.00, 0.00, 0),
    },
    "process": {
        "stamping": (0.72, 0.45, 0.03, 0.15, 0.05),
        "injection": (0.95, 0.65, 0.04, 0.00, 0.00),
        "stamping_overmold": (0.78, 0.85, 0.03, 0.15, 0.05),
        "molding": (0.90, 0.70, 0.02, 0.00, 0.00),
        "die_casting": (0.85, 0.70, 0.03, 0.00, 0.00),
        "casting": (0.85, 0.75, 0.03, 0.00, 0.00),
        "machining": (0.65, 0.85, 0.04, 0.10, 0.00),
        "forging": (0.75, 0.80, 0.03, 0.12, 0.04),
        "extrusion": (0.88, 0.50, 0.02, 0.00, 0.00),
        "wire_harness": (0.94, 0.90, 0.02, 0.00, 0.00),
        "electronic_assy": (0.96, 1.10, 0.02, 0.00, 0.00),
        "blow_molding": (0.90, 0.60, 0.02, 0.00, 0.00),
        "foam_molding": (0.92, 0.55, 0.01, 0.00, 0.00),
        "thermoforming": (0.85, 0.55, 0.02, 0.00, 0.00),
    },
    "non_self_process": {"bop_std", "assembly", "welding"},
    "finish": {
        "电泳": 18.00,
        "电泳黑": 18.00,
        "磷化": 6.00,
        "电镀锌": 22.00,
        "镀锌": 22.00,
        "热镀锌": 20.00,
        "达克罗": 32.00,
        "渗碳发黑": 28.00,
        "局部镀银": 165.00,
        "局部镀锡": 28.00,
        "镀镍": 38.00,
        "阳极氧化": 26.00,
        "喷粉": 16.00,
        "喷漆": 30.00,
        "钝化": 10.00,
        "三防漆": 24.00,
        "激光蚀刻Logo": 35.00,
        "无": 0.00,
    },
    "assembly": {
        "spot_weld_unit": 0.35,
        "assy_eol_base": 4.50,
    },
    "assembly_generic": {
        "assembly": 2.20,
        "assembly_mech": 2.40,
        "assembly_elec": 2.60,
        "assembly_eol": 4.50,
        "welding": 2.50,
        "wire_harness": 3.00,
        "electronic_assy": 3.50,
    },
    # 加工费物理驱动公开参照基准字典 (ref_mat_rate_cny_per_kg, base_cycle_fee_cny, source_ref)
    "process_ref_basis": {
        "stamping": (6.00, 0.25, "NHTSA DOT HS 811 666 Sec.9.5.2 CRS/SAPH钢基准加工锚"),
        "stamping_overmold": (12.00, 0.60, "钢塑嵌件包胶成形行业基准锚"),
        "injection": (18.00, 0.40, "Boothroyd DFMA 车用工程塑料标准注塑加工锚"),
        "molding": (20.00, 0.30, "EPDM/弹性体模压硫化行业基准锚"),
        "die_casting": (18.00, 1.20, "NHTSA Sec.9.5.4 Al-ADC12压铸基准加工锚"),
        "casting": (12.00, 1.50, "NHTSA Sec.9.5.3 铸铁/铝重力铸造基准加工锚"),
        "machining": (16.00, 1.80, "车用金属件CNC机加工基准加工锚"),
        "forging": (10.00, 1.20, "热/温锻钢件标准锻造加工锚"),
        "extrusion": (18.00, 0.50, "NHTSA Sec.9.5.4 Al-6061挤压型材基准锚"),
        "wire_harness": (14.00, 2.50, "NHTSA Sec.5.16.2 线束裁线压接缠绕解耦加工锚(与Cu/Al大宗料价解耦)"),
        "electronic_assy": (22.00, 3.00, "车规PCBA/SMT装联基准加工锚"),
        "blow_molding": (14.00, 0.45, "HDPE/PP中空吹塑基准加工锚"),
        "foam_molding": (16.00, 0.40, "PU发泡模塑基准加工锚"),
        "thermoforming": (14.00, 0.40, "片材热成形基准加工锚"),
    },
    # 涂装场景系数 (factor, source_ref)
    "coating_context_factors": {
        "STANDALONE_RACK": (1.00, "独立小件外协挂具电泳全额费率 (VE-V8基准 18 CNY/m2)"),
        "BIW_IMMERSION": (0.25, "白车身随车整池阴极电泳面积摊销系数 (NHTSA DOT HS 811 666 Sec.3.2 p.62)"),
    },
    "bop_keywords": [
        ("BUSH-NYLON", "尼龙耐磨衬套", 0.55),
        ("PIN-HINGE", "铰链中心销轴", 1.50),
        ("ACTUATOR", "通用执行器模块", 22.00),
        ("CLUSTER", "组合仪表总成", 160.00),
        ("SPEAKER", "车载扬声器", 15.00),
        ("BEARING", "标准滚动轴承", 12.00),
        ("CALIPER", "制动卡钳分总成", 85.00),
        ("WELDNUT", "焊接螺母组件", 0.45),
        ("SENSOR", "车规传感器", 18.00),
        ("AUDIO", "车载音频主机模块", 150.00),
        ("MOTOR", "直流驱动电机", 14.50),
        ("RELAY", "车规继电器", 8.50),
        ("VALVE", "控制电磁阀/单向阀", 16.00),
        ("HARN", "标准外购线束总成", 35.00),
        ("CONN", "防水多芯接插件", 2.20),
        ("BOLT", "标准紧固螺栓", 0.95),
        ("BUSH", "金属安装衬套", 1.80),
        ("BUMP", "橡胶缓冲垫", 0.80),
        ("CLIP", "金属/塑料卡扣", 0.35),
        ("FUSE", "继电器与保险丝盒", 28.00),
        ("PUMP", "液压/冷却泵总成", 45.00),
        ("SEAL", "标准密封圈/密封件", 3.20),
        ("SCR", "标准紧固螺钉", 0.18),
        ("SPR", "复位/承载弹簧", 0.60),
        ("PIN", "定位/铰链销轴", 1.50),
        ("BAT", "蓄电池/电芯模组", 180.00),
        ("ECU", "电子控制单元", 120.00),
        ("ECM", "发动机/域控制模块", 135.00),
        ("OBC", "车载控制器/充电模块", 145.00),
        ("PCB", "印刷电路板组件", 32.00),
        ("SW", "微动/控制开关", 2.40),
    ],
}

VALID_MAKE_OR_BUY = {"总成工序", "子组件", "子组件工序", "自制件", "外购BOP"}
VALID_SAFETY_FLAG = {"Y", "N"}


def _now_iso() -> str:
    return datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")


def _norm_str(val: Any) -> str:
    return "" if val is None else str(val).strip()


def _to_float(val: Any) -> Optional[float]:
    if val is None or isinstance(val, bool):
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


def _parse_opt_float(val: Any) -> Tuple[Optional[float], Optional[str]]:
    """严格解析可选数字单元格：空/横杠返回 (None, None)；非空但格式非法返回 (None, raw_str) 禁静默吞错。"""
    if val is None or isinstance(val, bool):
        return None, None
    if isinstance(val, (int, float)):
        return float(val), None
    s = str(val).strip()
    if not s or s in ("—", "-", "None", "N/A"):
        return None, None
    try:
        return float(s), None
    except ValueError:
        return None, s


def has_direct_quote(item: Dict[str, Any]) -> bool:
    """判定单行 BOM 是否具备含可核查来源的有效实价。"""
    u_cost = item.get("unit_cost_cny")
    return u_cost is not None and float(u_cost) > 0 and bool(str(item.get("cost_source", "") or "").strip())


def detect_bop_keyword(part_no: str) -> Optional[Tuple[str, str, float]]:
    up = str(part_no or "").upper()
    for kw, desc, price in COST_DICT["bop_keywords"]:
        if re.search(rf"(?<![A-Z]){re.escape(kw)}(?![A-Z])", up):
            return kw, desc, price
    return None


def parse_input_workbook(xlsx_path: str) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    if "RD-BOM输入表" not in wb.sheetnames:
        raise ValueError(f"缺少工作表 'RD-BOM输入表': {xlsx_path}")
    ws_bom = wb["RD-BOM输入表"]

    en_row = None
    for r in range(1, min(10, ws_bom.max_row + 1)):
        row_vals = [_norm_str(ws_bom.cell(r, c).value) for c in range(1, ws_bom.max_column + 1)]
        if "bom_level" in row_vals:
            en_row = r
            break
    if en_row is None:
        raise ValueError("未在 RD-BOM输入表 中找到英文字段表头行 (bom_level)")

    col_map: Dict[str, int] = {}
    for c in range(1, ws_bom.max_column + 1):
        key = _norm_str(ws_bom.cell(en_row, c).value)
        if key:
            col_map[key] = c

    # Locate data start row: skip requirement annotation row (e.g. row 6 '[全行必填*]')
    start_row = en_row + 1
    if start_row <= ws_bom.max_row:
        first_cell = _norm_str(ws_bom.cell(start_row, col_map["bom_level"]).value)
        if first_cell.startswith("["):
            start_row += 1

    bom_rows: List[Dict[str, Any]] = []
    for r in range(start_row, ws_bom.max_row + 1):
        raw_vals = [ws_bom.cell(r, c).value for c in range(1, ws_bom.max_column + 1)]
        if not any(v is not None and str(v).strip() != "" for v in raw_vals):
            continue
        malformed_fields: List[Tuple[str, str]] = []

        def _get_f(col_key: str) -> Optional[float]:
            if col_key not in col_map:
                return None
            v, bad = _parse_opt_float(ws_bom.cell(r, col_map[col_key]).value)
            if bad is not None:
                malformed_fields.append((col_key, bad))
            return v

        lvl_f = _get_f("bom_level")
        lvl = int(lvl_f) if lvl_f is not None and lvl_f.is_integer() else None
        if lvl_f is not None and not lvl_f.is_integer():
            malformed_fields.append(("bom_level", str(ws_bom.cell(r, col_map["bom_level"]).value)))
        item = {
            "row_idx": r,
            "bom_level": lvl,
            "bom_level_raw": ws_bom.cell(r, col_map["bom_level"]).value,
            "module": _norm_str(ws_bom.cell(r, col_map["module"]).value),
            "parent_part_no": _norm_str(ws_bom.cell(r, col_map["parent_part_no"]).value),
            "part_no": _norm_str(ws_bom.cell(r, col_map["part_no"]).value),
            "part_name": _norm_str(ws_bom.cell(r, col_map["part_name"]).value),
            "qty_per_parent": _get_f("qty_per_parent"),
            "make_or_buy": _norm_str(ws_bom.cell(r, col_map["make_or_buy"]).value),
            "material_grade": _norm_str(ws_bom.cell(r, col_map["material_grade"]).value),
            "process_family": _norm_str(ws_bom.cell(r, col_map["process_family"]).value),
            "unit_net_wt_kg": _get_f("unit_net_wt_kg"),
            "thickness_mm": _get_f("thickness_mm"),
            "surface_area_m2": _get_f("surface_area_m2"),
            "hole_count": _get_f("hole_count"),
            "weld_count": _get_f("weld_count"),
            "finish_intent": _norm_str(ws_bom.cell(r, col_map["finish_intent"]).value),
            "unit_cost_cny": _get_f("unit_cost_cny"),
            "cost_source": _norm_str(ws_bom.cell(r, col_map["cost_source"]).value),
            "function_hint": _norm_str(ws_bom.cell(r, col_map["function_hint"]).value),
            "safety_reg_flag": _norm_str(ws_bom.cell(r, col_map["safety_reg_flag"]).value),
            "visibility_zone": _norm_str(ws_bom.cell(r, col_map["visibility_zone"]).value),
            "note": _norm_str(ws_bom.cell(r, col_map["note"]).value),
            "mat_cost_cny": _get_f("mat_cost_cny"),
            "proc_cost_cny": _get_f("proc_cost_cny"),
            "finish_cost_cny": _get_f("finish_cost_cny"),
            "tooling_cost_cny": _get_f("tooling_cost_cny"),
            "coating_context": _norm_str(ws_bom.cell(r, col_map["coating_context"]).value) if "coating_context" in col_map else "",
            "_malformed_fields": malformed_fields,
            "evidence_source": f"INPUT:RD-BOM输入表!R{r}",
        }
        bom_rows.append(item)

    ctx: Dict[str, Any] = {"exists": False, "rows": {}}
    if "项目上下文与商业约束卡" in wb.sheetnames:
        ctx["exists"] = True
        ws_ctx = wb["项目上下文与商业约束卡"]
        for r in range(1, ws_ctx.max_row + 1):
            k = _norm_str(ws_ctx.cell(r, 1).value)
            v = ws_ctx.cell(r, 2).value
            if k:
                ctx["rows"][k] = {"row_idx": r, "value": v, "evidence_source": f"INPUT:项目上下文与商业约束卡!B{r}"}

    return bom_rows, ctx


def _extract_context(ctx_raw: Dict[str, Any]) -> Tuple[Dict[str, Any], List[Dict[str, Any]]]:
    defects: List[Dict[str, Any]] = []
    if not ctx_raw.get("exists"):
        defects.append({
            "sheet": "项目上下文与商业约束卡",
            "row_idx": "-",
            "module": "全局商业前提",
            "part_no": "CONTEXT-CARD",
            "field": "整表缺失",
            "tier": "上下文必填",
            "impact": "无法锁定研究对象、年量Q、周期L、回收期及法规红线",
            "owner": "RD / PM",
            "remediation": "在输入模板补充《项目上下文与商业约束卡》工作表及全部 7 项前提参数。",
        })
        return {}, defects

    rows = ctx_raw["rows"]

    def find_entry(prefix: str) -> Tuple[Optional[int], Any]:
        for k, meta in rows.items():
            if prefix in k:
                return meta["row_idx"], meta["value"]
        return None, None

    specs = [
        ("target_object", "目标主研究对象", "str", "无法锁定目标研究总成", "RD / PM", "填写目标研究对象名称与总成件号"),
        ("target_scope_level", "VAVE研究边界层", "str", "无法确定 L2 主分析层边界模式", "RD / VE", "填写 L1_FULL 或 L2_SINGLE"),
        ("annual_volume_q", "预估年产量 Q", "pos_float", "P4/P5 无法计算年化降本与回收期", "销售 / PM", "填写大于 0 的预估年产量（台/年）"),
        ("remaining_life_l", "剩余生命周期 L", "pos_float", "无法评估生命周期净收益", "PM / CE", "填写大于 0 的剩余生命周期（年）"),
        ("target_saving_rate", "目标单件降本率", "pos_float", "缺少项目降本达成判定基准", "管理层 / CE", "填写大于 0 的目标降本比例（如 0.12）"),
        ("max_payback_months", "允许最长静态回收期", "pos_float", "缺少投资回收期门禁阈值", "财务 / CE", "填写大于 0 的最长允许回收期（月）"),
        ("mandatory_redlines", "强制法规与冻结硬点", "str", "P2a/P4 Stage1 缺乏法规与硬点拦截基准", "RD / 质量法规", "填写强制法规（如ISO/ECE/IP等级）与冻结安装硬点"),
    ]

    parsed: Dict[str, Any] = {}
    for key, label, kind, impact, owner, rem in specs:
        r_idx, val = find_entry(label)
        valid = False
        if kind == "str":
            sval = _norm_str(val)
            if sval:
                parsed[key] = sval
                valid = True
        elif kind == "pos_float":
            fval = _to_float(val)
            if fval is not None and fval > 0:
                parsed[key] = fval
                valid = True
        if not valid:
            defects.append({
                "sheet": "项目上下文与商业约束卡",
                "row_idx": r_idx or "-",
                "module": "全局商业前提",
                "part_no": "CONTEXT-CARD",
                "field": label,
                "tier": "上下文必填",
                "impact": impact,
                "owner": owner,
                "remediation": rem,
            })

    r_anc, anchor_raw = find_entry("总成合同/目标总价")
    anc_val, anc_bad = _parse_opt_float(anchor_raw)
    if anc_bad is not None:
        defects.append({
            "sheet": "项目上下文与商业约束卡",
            "row_idx": r_anc or "-",
            "module": "全局商业前提",
            "part_no": "CONTEXT-CARD",
            "field": f"MALFORMED_NUMERIC_CELL:总成合同/目标总价({anc_bad!r})",
            "tier": "数值合法性*",
            "impact": "非法金额格式禁止静默转为None导致COST_L1误降级",
            "owner": "CE / PM",
            "remediation": "请修正总成合同/目标总价为纯数值或留空",
        })
    parsed["total_cost_anchor"] = anc_val

    # Optional context fields: host_home_post & coating_context
    host_raw = None
    host_row = None
    for lbl in ("主持部门", "主持人岗位", "主持岗位", "host_home_post"):
        r_h, v = find_entry(lbl)
        if v is not None and _norm_str(v):
            host_raw = _norm_str(v).upper()
            host_row = r_h
            break
    parsed["host_home_post"] = None
    if host_raw:
        if "RD" in host_raw or "研发" in host_raw:
            parsed["host_home_post"] = "RD"
        elif "VE" in host_raw or "价值工程" in host_raw:
            parsed["host_home_post"] = "VE"
        elif "CE" in host_raw or "成本" in host_raw:
            parsed["host_home_post"] = "CE"
        else:
            defects.append({
                "sheet": "项目上下文与商业约束卡",
                "row_idx": host_row or "-",
                "module": "全局商业前提",
                "part_no": "CONTEXT-CARD",
                "field": f"UNKNOWN_ENUM_VALUE:host_home_post({host_raw!r})",
                "tier": "治理枚举*",
                "impact": "未知主持岗位禁止静默忽略或降级绕过GATE-03",
                "owner": "PM",
                "remediation": "请将主持岗位明确填写为 RD / VE / CE 之一",
            })

    coat_raw = None
    coat_row = None
    for lbl in ("涂装场景", "电泳场景", "coating_context"):
        r_c, v = find_entry(lbl)
        if v is not None and _norm_str(v):
            coat_raw = _norm_str(v).upper()
            coat_row = r_c
            break
    parsed["coating_context"] = None
    if coat_raw:
        if "BIW" in coat_raw or "白车身" in coat_raw or "整车" in coat_raw:
            parsed["coating_context"] = "BIW_IMMERSION"
        elif "STANDALONE" in coat_raw or "挂具" in coat_raw or "RACK" in coat_raw:
            parsed["coating_context"] = "STANDALONE_RACK"
        else:
            defects.append({
                "sheet": "项目上下文与商业约束卡",
                "row_idx": coat_row or "-",
                "module": "全局商业前提",
                "part_no": "CONTEXT-CARD",
                "field": f"UNKNOWN_ENUM_VALUE:coating_context({coat_raw!r})",
                "tier": "涂装场景枚举*",
                "impact": "未识别的coating_context禁止静默忽略",
                "owner": "ME / RD",
                "remediation": "请将涂装场景填写为 STANDALONE_RACK 或 BIW_IMMERSION",
            })

    return parsed, defects


def validate_all(
    bom_rows: List[Dict[str, Any]],
    ctx_raw: Dict[str, Any],
    host_post: Optional[str] = None,
    target_assembly: Optional[str] = None,
    cli_anchor: Optional[float] = None,
) -> Dict[str, Any]:
    missing_records: List[Dict[str, Any]] = []
    ctx_parsed, ctx_defects = _extract_context(ctx_raw)
    missing_records.extend(ctx_defects)

    if cli_anchor is not None:
        ctx_parsed["total_cost_anchor"] = cli_anchor

    if not bom_rows:
        missing_records.append({
            "sheet": "RD-BOM输入表",
            "row_idx": "-",
            "module": "全局BOM",
            "part_no": "-",
            "field": "BOM明细行全部为空",
            "tier": "全行必填*",
            "impact": "无BOM输入无法开展任何成本与功能分析",
            "owner": "RD",
            "remediation": "按 RD_输入模版-v4.0.xlsx 填入至少 1 个总成及底层零件BOM明细。",
        })
        return {
            "status": "BLOCKED",
            "missing_count": len(missing_records),
            "missing_records": missing_records,
            "context": ctx_parsed,
            "assemblies": {},
            "target_assembly": None,
        }

    # First pass: locate L1 assemblies and immediately isolate target assembly scope
    l1_candidates_by_id: Dict[str, List[Dict[str, Any]]] = {}
    for it in bom_rows:
        if it["bom_level"] == 1 and it["part_no"]:
            l1_candidates_by_id.setdefault(it["part_no"], []).append(it)

    chosen_id = target_assembly
    if not chosen_id:
        obj_txt = ctx_parsed.get("target_object", "")
        for aid in l1_candidates_by_id:
            if aid in obj_txt:
                chosen_id = aid
                break
        if not chosen_id and len(l1_candidates_by_id) == 1:
            chosen_id = next(iter(l1_candidates_by_id))
        elif not chosen_id and len(l1_candidates_by_id) > 1:
            missing_records.append({
                "sheet": "RD-BOM输入表",
                "row_idx": "-",
                "module": "-",
                "part_no": ", ".join(l1_candidates_by_id.keys()),
                "field": "AMBIGUOUS_TARGET_ASSEMBLY:工作簿存在多个L1总成且未指定研究对象",
                "tier": "作用域隔离*",
                "impact": "多总成混用存在串总成风险，禁止静默选取第一个L1",
                "owner": "RD / PM",
                "remediation": "请在目标主研究对象中标明总成件号或传入 --target-assembly 参数",
            })

    if not chosen_id or chosen_id not in l1_candidates_by_id:
        missing_records.append({
            "sheet": "RD-BOM输入表",
            "row_idx": "-",
            "module": "-",
            "part_no": chosen_id or "-",
            "field": "未找到目标L1总成",
            "tier": "拓扑一致性*",
            "impact": "无法锁定VAVE研究总成对象",
            "owner": "RD / PM",
            "remediation": "在RD-BOM输入表填写有效 L1 总成并在上下文卡绑定",
        })
        return {
            "status": "BLOCKED",
            "missing_count": len(missing_records),
            "missing_records": missing_records,
            "context": ctx_parsed,
            "assemblies": {},
            "target_assembly": None,
        }

    chosen_l1 = l1_candidates_by_id[chosen_id][0]
    chosen_module = chosen_l1["module"]

    def _collect_subtree_row_idxs(seed_ids: List[str]) -> set:
        row_idxs = set()
        node_ids = set(seed_ids)
        for it in bom_rows:
            if it["bom_level"] == 1 and it["part_no"] in node_ids:
                row_idxs.add(it["row_idx"])
        changed = True
        while changed:
            changed = False
            for it in bom_rows:
                if it["row_idx"] in row_idxs or it["bom_level"] == 1:
                    continue
                if it["parent_part_no"] in node_ids:
                    row_idxs.add(it["row_idx"])
                    changed = True
                    if it["part_no"] and it["make_or_buy"] != "外购BOP":
                        node_ids.add(it["part_no"])
        return row_idxs

    other_l1_ids = [aid for aid in l1_candidates_by_id if aid != chosen_id]
    other_row_idxs = _collect_subtree_row_idxs(other_l1_ids) if other_l1_ids else set()
    target_row_idxs = _collect_subtree_row_idxs([chosen_id])

    # Include any orphan/malformed rows in the same module not belonging to other assemblies
    for it in bom_rows:
        if it["row_idx"] in target_row_idxs or it["row_idx"] in other_row_idxs:
            continue
        if it["bom_level"] == 1:
            continue
        if chosen_module and it["module"] == chosen_module:
            target_row_idxs.add(it["row_idx"])
        elif not chosen_module and not other_l1_ids:
            target_row_idxs.add(it["row_idx"])

    scoped_rows = [it for it in bom_rows if it["row_idx"] in target_row_idxs]

    seen_part_nos: Dict[str, int] = {}
    part_map: Dict[str, Dict[str, Any]] = {}

    for it in scoped_rows:
        r = it["row_idx"]
        mod = it["module"] or "(未填模块)"
        pno = it["part_no"] or f"(行{r}缺件号)"
        mob = it["make_or_buy"]
        proc = it["process_family"]

        def add_def(field_name: str, tier: str, impact: str, owner: str, remediation: str) -> None:
            missing_records.append({
                "sheet": "RD-BOM输入表",
                "row_idx": r,
                "module": mod,
                "part_no": pno,
                "field": field_name,
                "tier": tier,
                "impact": impact,
                "owner": owner,
                "remediation": remediation,
            })

        for mf_col, mf_raw in it.get("_malformed_fields", []):
            add_def(
                f"MALFORMED_NUMERIC_CELL:{mf_col}({mf_raw!r})",
                "数值合法性*",
                "非法数字格式禁止静默置空或降级",
                "RD / CE",
                f"请将 {mf_col} 列值 {mf_raw!r} 修正为合法数值或留空",
            )
        if it.get("coating_context") and it["coating_context"] not in COST_DICT["coating_context_factors"]:
            add_def(
                f"UNKNOWN_ENUM_VALUE:coating_context({it['coating_context']!r})",
                "涂装场景枚举*",
                "未知coating_context禁止静默忽略",
                "ME / RD",
                "请设为 STANDALONE_RACK 或 BIW_IMMERSION",
            )

        # 1. 全行必填 (*) — 通用支持 L1..Ln 任意深度 BOM
        if it["bom_level"] is None or it["bom_level"] < 1:
            add_def("层级*(bom_level)", "全行必填*", "无法确定零件在L1..Ln BOM树中的层级", "RD", "填写大于等于 1 的整数层级 (如 1/2/3/4)")
        if not it["module"]:
            add_def("模块*(module)", "全行必填*", "无法归属所属总成模块", "RD", "填写所属模块名称（如 电动门锁）")
        if not it["parent_part_no"]:
            add_def("父件编号*(parent_part_no)", "全行必填*", "无法构建BOM父子归树关系", "RD", "L1填 '—'，L2/L3填对应父件编号")
        if not it["part_no"]:
            add_def("零部件编号*(part_no)", "全行必填*", "无法唯一标识零件及下游FMEA/创新绑定", "RD", "填写唯一零部件编号")
        else:
            if it["part_no"] in seen_part_nos:
                add_def(
                    f"重复零部件编号({it['part_no']})",
                    "拓扑唯一性*",
                    f"与第 {seen_part_nos[it['part_no']]} 行件号冲突，导致归集重复",
                    "RD",
                    "保证每个零部件编号在目标总成BOM中唯一",
                )
            else:
                seen_part_nos[it["part_no"]] = r
                part_map[it["part_no"]] = it
        if not it["part_name"]:
            add_def("零部件名称*(part_name)", "全行必填*", "P2a功能定义与P2b 5人评分无法识别零件物理功能", "RD", "填写清晰的中文零部件名称")
        if it["qty_per_parent"] is None or it["qty_per_parent"] <= 0:
            add_def("单套用量*(qty_per_parent)", "全行必填*", "P1无法按用量归集净重与成本占比", "RD", "填写大于 0 的单套用量")
        if mob not in VALID_MAKE_OR_BUY:
            add_def(f"属性分类*(make_or_buy={mob or '空'})", "全行必填*", "无法区分自制件/外购BOP/子组件/总成工序", "RD", f"必须为 {sorted(VALID_MAKE_OR_BUY)} 之一")
        if not proc:
            add_def("主工艺族*(process_family)", "全行必填*", "P1无法选择工艺利用率与加工倍率", "RD / ME", "填写标准工艺族（如 stamping/injection/bop_std/assembly）")
        if it["safety_reg_flag"] not in VALID_SAFETY_FLAG:
            add_def("安全法规件*(safety_reg_flag)", "全行必填*", "P2a/P4无法触发安全红线与一票否决保护", "RD / 质量法规", "填写 'Y' 或 'N'")
        if not it["visibility_zone"]:
            add_def("可视性分区*(visibility_zone)", "全行必填*", "P2a/P3-4无法识别C区隐蔽冗余装饰件", "RD / 市场", "填写 A-高可见 / B-偶见 / C-隐蔽不可见")

        # 2. 自制件必填 (†)
        direct_quote = has_direct_quote(it)
        if it["unit_cost_cny"] is not None and it["unit_cost_cny"] <= 0:
            add_def("现有单价_CNY‡(unit_cost_cny<=0)", "条件必填‡", "实价必须大于0", "CE / 采购", "填写大于0的实价或留空")
        if mob == "自制件":
            if not it["material_grade"]:
                add_def("材料牌号†(material_grade)", "自制件必填†", "P1无法核定材料基准单价与废料回收价", "RD", "填写材料牌号（需与01成本字典匹配）")
            elif not direct_quote and it["material_grade"] not in COST_DICT["materials"]:
                add_def(f"材料牌号未入字典({it['material_grade']})", "字典匹配*", "严禁无字典兜底编造材料单价", "CE / RD", "核实牌号拼写或在输入表补充实价，禁止静默估值")

            if it["unit_net_wt_kg"] is None or it["unit_net_wt_kg"] <= 0:
                add_def("单件净重_kg†(unit_net_wt_kg)", "自制件必填†", "P1无法反算毛重材料费与动态加工费", "RD", "从CAD模型读取真实净重(kg)并填入，严禁填假值")

            if not direct_quote:
                if it["surface_area_m2"] is None or it["surface_area_m2"] < 0:
                    add_def("单件表面积_m2†(surface_area_m2)", "自制件必填†", "P1无法计算表面处理费，导致P2c RULE-2失效", "RD", "从CAD模型读取表面积(m2)并填入（可为0）")

                if not it["finish_intent"]:
                    add_def("表面处理†(finish_intent)", "自制件必填†", "P1无法判断涂装重叠及表面处理费", "RD / ME", "填写表面处理类型（无表面处理请填 '无'）")
                elif it["finish_intent"] not in COST_DICT["finish"]:
                    add_def(f"表面处理未入字典({it['finish_intent']})", "字典匹配*", "严禁使用默认费率静默估算未定义工艺", "CE / ME", "匹配01字典标准表面处理名称或提供实价")

                if proc in ("stamping", "stamping_overmold"):
                    if it["thickness_mm"] is None or it["thickness_mm"] <= 0:
                        add_def("料厚_mm†(thickness_mm)", "冲压自制必填†", "P1无法判定厚板加工复杂度增量及安全截面基线", "RD / ME", "填写大于 0 的冲压料厚(mm)")
                    if it["hole_count"] is not None and it["hole_count"] < 0:
                        add_def("孔数/特征数†(hole_count<0)", "冲压自制必填†", "孔数不能为负", "RD / ME", "填写非负整数或留空（留空将挂诚实黄签按0保守估算）")

                if proc and proc not in COST_DICT["process"]:
                    add_def(f"工艺族未入字典({proc})", "字典匹配*", "严禁静默套用stamping默认利用率估算加工费", "CE / ME", "填写01字典已定义工艺族或提供实价")

        elif mob == "外购BOP":
            if not direct_quote and detect_bop_keyword(it["part_no"]) is None:
                add_def(f"BOP标准件未匹配词根({it['part_no']})", "字典匹配*", "严禁使用0.50默认兜底价估算未知外购件", "CE / 采购", "补充现有单价_CNY或使用标准BOP词根命名")
            if it["finish_intent"] and not direct_quote and it["finish_intent"] not in COST_DICT["finish"]:
                add_def(f"表面处理未入字典({it['finish_intent']})", "字典匹配*", "表面处理费率缺失", "CE / ME", "匹配01字典标准表面处理名称")

        # 3. 条件必填 (‡)
        if proc == "welding" and it["weld_count"] is None:
            add_def("焊点/连接点数‡(weld_count)", "条件必填‡", "P1无法核算焊装工序成本", "ME / RD", "填写总成焊点数")
        if it["unit_cost_cny"] is not None and not it["cost_source"]:
            add_def("成本来源‡(cost_source)", "条件必填‡", "有实价但缺溯源来源，无法通过零臆想审计", "CE / 采购", "填写报价单/CBD/ERP等成本来源说明")

    # 4. BOM 树拓扑一致性校验（仅在目标总成作用域内，支持 L1..Ln 任意层级与环路检测）
    for it in scoped_rows:
        lvl = it["bom_level"]
        pno = it["part_no"]
        parent = it["parent_part_no"]
        if lvl is not None and lvl >= 2 and parent:
            if parent not in part_map:
                missing_records.append({
                    "sheet": "RD-BOM输入表",
                    "row_idx": it["row_idx"],
                    "module": it["module"] or "-",
                    "part_no": pno or "-",
                    "field": f"孤儿父件编号({parent})",
                    "tier": "拓扑一致性*",
                    "impact": "父件在目标总成BOM中不存在，无法归集至L2/L1总成",
                    "owner": "RD",
                    "remediation": f"修正 parent_part_no='{parent}' 或补充对应父件行",
                })
            else:
                p_lvl = part_map[parent]["bom_level"]
                if p_lvl != lvl - 1:
                    missing_records.append({
                        "sheet": "RD-BOM输入表",
                        "row_idx": it["row_idx"],
                        "module": it["module"] or "-",
                        "part_no": pno or "-",
                        "field": f"BOM层级跳跃(当前L{lvl},父件L{p_lvl})",
                        "tier": "拓扑一致性*",
                        "impact": "破坏多层级归树与防重计价规则",
                        "owner": "RD",
                        "remediation": "确保 Ln 父件为 L(n-1) 逐层连续",
                    })
                vis = {pno}
                cur_p = parent
                while cur_p in part_map:
                    if cur_p in vis:
                        missing_records.append({
                            "sheet": "RD-BOM输入表",
                            "row_idx": it["row_idx"],
                            "module": it["module"] or "-",
                            "part_no": pno or "-",
                            "field": f"BOM父子环路({pno}->{cur_p})",
                            "tier": "拓扑一致性*",
                            "impact": "BOM树存在闭环导致无限递归",
                            "owner": "RD",
                            "remediation": "解除父子编号循环引用",
                        })
                        break
                    vis.add(cur_p)
                    cur_p = part_map[cur_p]["parent_part_no"]

    if missing_records:
        return {
            "status": "BLOCKED",
            "missing_count": len(missing_records),
            "missing_records": missing_records,
            "context": ctx_parsed,
            "assemblies": {},
            "target_assembly": None,
        }

    # Build arbitrary depth (L1..Ln) assembly tree for scoped target assembly
    children_map: Dict[str, List[str]] = {}
    for it in scoped_rows:
        pp = it["parent_part_no"]
        if it["bom_level"] >= 2 and pp in part_map:
            children_map.setdefault(pp, []).append(it["part_no"])

    # Non-leaf 自制件 & empty 子组件 hard blocking (ISS-P0-03)
    for it in scoped_rows:
        pno = it["part_no"]
        mob = it["make_or_buy"]
        has_children = bool(children_map.get(pno))
        if mob == "自制件" and has_children:
            missing_records.append({
                "sheet": "RD-BOM输入表",
                "row_idx": it["row_idx"],
                "module": it["module"] or "-",
                "part_no": pno,
                "field": f"非叶自制件含有下级子件({pno})",
                "tier": "拓扑语义*",
                "impact": "自制件若直接挂下级子件会导致本体材料费或工序费静默漏计",
                "owner": "RD / ME",
                "remediation": "拆分为 '子组件' 节点行 + 独立叶级 '自制件' 本体行",
            })
        if it["bom_level"] >= 2 and mob == "子组件" and not has_children:
            missing_records.append({
                "sheet": "RD-BOM输入表",
                "row_idx": it["row_idx"],
                "module": it["module"] or "-",
                "part_no": pno,
                "field": f"空子组件无下级子件({pno})",
                "tier": "拓扑语义*",
                "impact": "子组件无下级底层物理件会导致材料与功能载体缺失",
                "owner": "RD",
                "remediation": "补充下级叶零件或将该行修改为 '自制件'/'外购BOP'",
            })

    def _trace_l1_l2_and_cum_qty(part_no: str) -> Tuple[Optional[str], Optional[str], float]:
        cur = part_no
        l2_cand = None
        seen_t = set()
        cum_qty = 1.0
        while cur in part_map and cur not in seen_t:
            seen_t.add(cur)
            node = part_map[cur]
            q_step = float(node.get("qty_per_parent") or 1.0)
            cum_qty *= q_step
            if node["bom_level"] == 2:
                l2_cand = cur
            if node["bom_level"] == 1:
                return cur, l2_cand or cur, round(cum_qty, 6)
            cur = node["parent_part_no"]
        return None, None, 1.0

    assemblies: Dict[str, Dict[str, Any]] = {}
    for it in scoped_rows:
        if it["bom_level"] == 1:
            l1_copy = dict(it)
            l1_copy["cumulative_qty"] = round(float(it.get("qty_per_parent") or 1.0), 6)
            assemblies[it["part_no"]] = {
                "l1": l1_copy,
                "l2_subs": [],
                "non_leaf_subs": [],
                "leaf_parts": [],
                "max_depth": 1,
            }
    for it in scoped_rows:
        lvl = it["bom_level"]
        if lvl >= 2:
            l1_no, l2_no, cum_qty = _trace_l1_l2_and_cum_qty(it["part_no"])
            if not l1_no or l1_no not in assemblies:
                missing_records.append({
                    "sheet": "RD-BOM输入表",
                    "row_idx": it["row_idx"],
                    "module": it["module"] or "-",
                    "part_no": it["part_no"] or "-",
                    "field": f"ORPHAN_BOM_ROW:无法回溯至L1({it['parent_part_no']})",
                    "tier": "拓扑一致性*",
                    "impact": "断链/孤立子件禁止静默丢弃忽略",
                    "owner": "RD",
                    "remediation": "检查父件编号 parent_part_no 并确保完整挂接至目标L1总成",
                })
                continue
            assemblies[l1_no]["max_depth"] = max(assemblies[l1_no]["max_depth"], lvl)
            has_children = bool(children_map.get(it["part_no"]))
            it_copy = dict(it)
            it_copy["top_l2_sub_id"] = l2_no if l2_no else l1_no
            it_copy["cumulative_qty"] = cum_qty
            if it["make_or_buy"] in ("子组件", "总成工序", "子组件工序") or has_children:
                assemblies[l1_no]["non_leaf_subs"].append(it_copy)
                if lvl == 2:
                    assemblies[l1_no]["l2_subs"].append(it_copy)
            else:
                assemblies[l1_no]["leaf_parts"].append(it_copy)
    # Normalize 2-layer leaf top_l2_sub_id to L1 assembly id
    for l1_no, grp_val in assemblies.items():
        if grp_val["max_depth"] <= 2:
            for lp in grp_val["leaf_parts"]:
                lp["top_l2_sub_id"] = l1_no

    grp = assemblies[chosen_id]
    l1 = grp["l1"]
    leaves = grp["leaf_parts"]
    if not leaves:
        missing_records.append({
            "sheet": "RD-BOM输入表",
            "row_idx": l1["row_idx"],
            "module": l1["module"] or "-",
            "part_no": chosen_id,
            "field": "目标总成无底层物理件",
            "tier": "拓扑语义*",
            "impact": "缺少底层物理件无法构建成本与功能基线",
            "owner": "RD",
            "remediation": "为目标总成补充至少 1 个底层自制件或外购BOP行",
        })

    if missing_records:
        return {
            "status": "BLOCKED",
            "missing_count": len(missing_records),
            "missing_records": missing_records,
            "context": ctx_parsed,
            "assemblies": {},
            "target_assembly": None,
        }

    priced_leaves = [lp for lp in leaves if has_direct_quote(lp)]
    unpriced_leaves = [lp for lp in leaves if not has_direct_quote(lp)]
    anchor = ctx_parsed.get("total_cost_anchor") or l1["unit_cost_cny"]

    if len(unpriced_leaves) == 0:
        cost_mode = "COST_L1"
        yellow_signs: List[str] = []
    elif len(priced_leaves) > 0 and len(unpriced_leaves) > 0:
        cost_mode = "COST_L1_MIXED"
        yellow_signs = ["YS_MIXED_QUOTE_PARTIAL_EST", "YS_NO_CAL_CLOSED", "YS_RATE_DASH"]
    elif anchor is not None:
        cost_mode = "COST_L2"
        yellow_signs = ["YS_NO_CAL_CLOSED", "YS_RATE_DASH"]
    else:
        cost_mode = "COST_L3"
        yellow_signs = ["YS_NO_ACTUAL_COST_CI_ONLY", "YS_NO_CAL_CLOSED", "YS_RATE_DASH"]

    hole_unspecified_parts = [
        lp["part_no"]
        for lp in leaves
        if not has_direct_quote(lp)
        and lp["make_or_buy"] == "自制件"
        and lp["process_family"] in ("stamping", "stamping_overmold")
        and lp["hole_count"] is None
    ]
    if hole_unspecified_parts:
        yellow_signs.append("YS_HOLE_COUNT_UNSPECIFIED")

    analysis_level = "L2_SUBASSEMBLY_PRIMARY" if grp["max_depth"] >= 3 else "L1_TO_L2_LEAF"

    dup_finish_hits: List[str] = []
    overspec_hits: List[str] = []
    for lp in leaves:
        if l1["finish_intent"] and lp["finish_intent"] and lp["finish_intent"] != "无":
            dup_finish_hits.append(f"{l1['part_no']}({l1['finish_intent']}) vs {lp['part_no']}({lp['finish_intent']})")
        if COST_DICT["finish"].get(lp["finish_intent"], 0.0) >= 100.0:
            overspec_hits.append(f"{lp['part_no']}(高溢价涂镀 {lp['finish_intent']} 过剩风险)")
        if lp["visibility_zone"].startswith("C") and any(
            tok in lp["finish_intent"] for tok in ("Logo", "喷漆", "高光", "外观", "装饰")
        ):
            overspec_hits.append(f"{lp['part_no']}(C区隐蔽纯外观修饰({lp['finish_intent']})冗余)")

    bop_hits = [lp["part_no"] for lp in leaves if lp["make_or_buy"] == "外购BOP"]
    multi_qty = [lp["part_no"] for lp in leaves if (lp.get("cumulative_qty") or lp["qty_per_parent"]) > 1]
    if host_post and str(host_post).strip().upper() not in ("RD", "VE", "CE"):
        missing_records.append({
            "sheet": "CLI参数",
            "row_idx": "-",
            "module": "全局商业前提",
            "part_no": "CONTEXT-CARD",
            "field": f"UNKNOWN_ENUM_VALUE:host_post({host_post!r})",
            "tier": "治理枚举*",
            "impact": "非法--host-post参数禁止静默回退",
            "owner": "PM",
            "remediation": "请传入 RD / VE / CE 之一",
        })
        return {
            "status": "BLOCKED",
            "missing_count": len(missing_records),
            "missing_records": missing_records,
            "context": ctx_parsed,
            "assemblies": {},
            "target_assembly": None,
        }
    host_declared = bool(host_post or ctx_parsed.get("host_home_post"))
    eff_host_post: Optional[str] = (
        str(host_post).strip().upper() if host_post else ctx_parsed.get("host_home_post")
    )
    if eff_host_post == "RD":
        anti_self_sign = "ANTI_SELF_SIGN_ALERT"
    elif eff_host_post in ("VE", "CE"):
        anti_self_sign = "NORMAL"
    else:
        anti_self_sign = "UNDECLARED_REQUIRES_INDEPENDENT_SIGN"
    if not host_declared and "YS_UNDECLARED_HOST_POST" not in yellow_signs:
        yellow_signs.append("YS_UNDECLARED_HOST_POST")

    checks = [
        {
            "check_id": "CHK-00",
            "name": "前置三级必填与字典零兜底门禁",
            "status": "WARN" if hole_unspecified_parts else "PASS",
            "detail": (
                f"锁定目标总成={chosen_id} 核验 {len(scoped_rows)} 行BOM(工作簿总计{len(bom_rows)}行)与7项上下文前提，0阻断缺失；"
                + (
                    f"冲压件 {hole_unspecified_parts} 未公开hole_count，禁脑补，按0保守计算并挂 YS_HOLE_COUNT_UNSPECIFIED"
                    if hole_unspecified_parts
                    else ("COST_L1直用实价免除估算几何项" if cost_mode == "COST_L1" else "0未定义字典项")
                )
            ),
            "evidence_source": "SOP:SOP-E1#2.1",
        },
        {
            "check_id": "CHK-01",
            "name": "成本列嗅探与防编造模式判定",
            "status": "PASS" if cost_mode == "COST_L1" else "WARN",
            "detail": (
                f"判定模式={cost_mode} (实价叶件={len(priced_leaves)}/{len(leaves)})；"
                + ("混价BOM实价直采+无实价四段式归一(YS_MIXED_QUOTE_PARTIAL_EST)" if cost_mode == "COST_L1_MIXED" else "无实价禁止编造合同单价，仅以四段式占比CI驱动")
            ),
            "evidence_source": "SOP:SOP-E1#2.2",
        },
        {
            "check_id": "CHK-02",
            "name": "父子表面处理冲突与过剩预警",
            "status": "WARN" if (dup_finish_hits or overspec_hits) else "PASS",
            "detail": f"涂装冲突={len(dup_finish_hits)}处；过剩/隐蔽冗余={len(overspec_hits)}处: {overspec_hits}",
            "evidence_source": "INPUT:RD-BOM输入表",
        },
        {
            "check_id": "CHK-03",
            "name": "主分析层级锁定与多层级防重检查",
            "status": "PASS",
            "detail": f"目标总成={chosen_id} (深度={grp['max_depth']}层, L2子组件={len(grp['l2_subs'])}个, 底层件={len(leaves)}个) -> {analysis_level}",
            "evidence_source": "SOP:SOP-E2#2",
        },
        {
            "check_id": "CHK-04",
            "name": "外购BOP标准件词根识别",
            "status": "PASS",
            "detail": f"识别 {len(bop_hits)} 项外购BOP标准件: {bop_hits}",
            "evidence_source": "DICT:bop_keywords",
        },
        {
            "check_id": "CHK-05",
            "name": "单件净重/面积×用量归集校验",
            "status": "PASS",
            "detail": f"识别 {len(multi_qty)} 项多用量零件({multi_qty})，严格按父链cumulative_qty归集",
            "evidence_source": "SOP:SOP-E1#2.3",
        },
        {
            "check_id": "CHK-06",
            "name": "总成连接/EOL工序与防自签校验",
            "status": "WARN" if (eff_host_post == "RD" or not host_declared) else "PASS",
            "detail": (
                (
                    f"host_home_post={eff_host_post} -> {anti_self_sign}"
                    if host_declared
                    else f"主持岗位未显式声明(保持None，挂 YS_UNDECLARED_HOST_POST 并锁定 GATE-03) -> {anti_self_sign}"
                )
                + (" (ALERT_INDEPENDENT_REVIEW_REQUIRED: RD主持须独立复核签字)" if eff_host_post == "RD" else "")
                + f"; weld_count={l1['weld_count']}"
            ),
            "evidence_source": "SOP:ref-intake-governance-and-dict#3",
        },
    ]

    return {
        "status": "PASS",
        "missing_count": 0,
        "missing_records": [],
        "context": ctx_parsed,
        "host_home_post": eff_host_post,
        "anti_self_sign_flag": anti_self_sign,
        "target_assembly": chosen_id,
        "analysis_level": analysis_level,
        "cost_mode": cost_mode,
        "yellow_signs": yellow_signs,
        "checks": checks,
        "assemblies_overview": {
            aid: {
                "module": g["l1"]["module"],
                "max_depth": g["max_depth"],
                "l2_sub_count": len(g["l2_subs"]),
                "leaf_count": len(g["leaf_parts"]),
            }
            for aid, g in assemblies.items()
        },
        "target_group": grp,
    }


def write_missing_checklist_md(out_path: str, xlsx_path: str, missing_records: List[Dict[str, Any]]) -> None:
    lines = [
        "# 《缺失数据明细与补充清单》（P0 硬阻断中止报告）",
        "",
        f"- **输入文件**：`{xlsx_path}`",
        f"- **检测时间**：`{_now_iso()}`",
        f"- **门禁结论**：`BLOCKED`（共检出 **{len(missing_records)}** 项缺失或违规异常，严禁静默填假值，已强制中止下游所有步骤）",
        "",
        "| 序号 | 工作表 | 行号 | 模块 | 零部件编号 | 缺失/异常字段 | 必填等级 | 下游影响 | 责任人 | 补充要求 |",
        "|---|---|---|---|---|---|---|---|---|---|",
    ]
    for idx, rec in enumerate(missing_records, start=1):
        lines.append(
            f"| {idx} | {rec['sheet']} | {rec['row_idx']} | {rec['module']} | `{rec['part_no']}` | "
            f"{rec['field']} | {rec['tier']} | {rec['impact']} | {rec['owner']} | {rec['remediation']} |"
        )
    lines.extend([
        "",
        "## 下一步处置要求",
        "1. 请上述责任人直接在原输入模板补齐缺失字段后重新提交；",
        "2. 严禁任何环节手工假设重量、材料牌号或编造单价强行推进 P1~P4。",
    ])
    with open(out_path, "w", encoding="utf-8") as fp:
        fp.write("\n".join(lines) + "\n")


def format_usage_guide(reason: str) -> str:
    """生成无合法输入/不可识别输入时的标准《VAVE Skill 操作指引》（严禁编造或创建脏目录）。"""
    return "\n".join([
        "# 《VAVE Skill 操作指引》",
        "",
        f"> **前置拦截原因**：{reason}",
        "> 已立即中止执行，未创建任何运行或输出目录。",
        "",
        "## 1. 标准输入模板与支持格式",
        "- **标准模板路径**：`./RD_输入模版-v4.0.xlsx`",
        "- **支持文件格式**：仅支持 `.xlsx` Excel 工作簿（须包含模板标准工作表与英文字段表头）。",
        "",
        "## 2. 必填工作表与关键必填项摘要",
        "1. **`RD-BOM输入表`（前 10 行须含 `bom_level` 表头）**：",
        "   - **全行必填 `*`**：BOM 层级（`bom_level`: 1/2/3/...）、模块（`module`）、父件编号（`parent_part_no`）、零部件编号（`part_no`）、零部件名称（`part_name`）、单套用量（`qty_per_parent > 0`）、属性分类（`make_or_buy`）、主工艺族（`process_family`）、安全法规件标识（`safety_reg_flag`: `Y`/`N`）、可视性分区（`visibility_zone`）；",
        "   - **自制件必填 `†`**：材料牌号（`material_grade`）、单件净重 kg（`unit_net_wt_kg`）；若无含来源有效实价，还须填表面积（`surface_area_m2`）、表面处理（`finish_intent`）及冲压料厚（`thickness_mm`）；",
        "   - **条件必填 `‡`**：焊装/有实价时分别补齐 `weld_count` 与 `cost_source`。",
        "2. **`项目上下文与商业约束卡`**：",
        "   - 目标主研究对象、VAVE 研究边界层、预估年产量 `Q`、剩余生命周期 `L`、目标单件降本率、允许最长静态回收期、强制法规与冻结硬点。",
        "",
        "## 3. 完善输入后的标准调用示例",
        "- **对话调用示例**：`请使用 vave-proposal-maker 对 ./RD_输入模版-v4.0.xlsx 执行 VAVE 全链路分析`",
        "- **命令行调用示例**：",
        "  1. `python .agents/skills/vave-proposal-maker/scripts/pipeline_state.py init --run-dir outputs/audit_trail/<run_id> --final-dir outputs/final --input <path/to/input.xlsx>`",
        "  2. `python .agents/skills/vave-p0-p1-intake-cost/scripts/p0_input_validator.py --input <path/to/input.xlsx> --run-dir outputs/audit_trail/<run_id>`",
    ])


def preflight_check_input(input_path: Optional[str]) -> Tuple[bool, str]:
    """
    只读前置输入拦截：
    校验路径非空、存在、为 .xlsx、可正常打开且符合 RD_输入模版-v4.0.xlsx 必填工作表与表头结构。
    """
    raw = "" if input_path is None else str(input_path).strip()
    if not raw:
        return False, "未附带输入文件路径"
    if not os.path.isfile(raw):
        return False, f"输入文件路径不存在或不是有效文件: {raw}"
    if not raw.lower().endswith(".xlsx"):
        return False, f"文件格式不可识别（仅支持 .xlsx 工作簿）: {raw}"

    wb = None
    try:
        wb = openpyxl.load_workbook(raw, read_only=True, data_only=True)
        sheets = set(wb.sheetnames)
        if "RD-BOM输入表" not in sheets or "项目上下文与商业约束卡" not in sheets:
            return False, "工作簿缺少必填工作表（RD-BOM输入表 / 项目上下文与商业约束卡）或不符合 RD_输入模版-v4.0.xlsx 表头结构"
        ws_bom = wb["RD-BOM输入表"]
        has_header = False
        for row in ws_bom.iter_rows(min_row=1, max_row=10, values_only=True):
            vals = [_norm_str(v) for v in row]
            if "bom_level" in vals:
                has_header = True
                break
        if not has_header:
            return False, "工作簿缺少必填工作表（RD-BOM输入表 / 项目上下文与商业约束卡）或不符合 RD_输入模版-v4.0.xlsx 表头结构"
    except Exception as exc:
        return False, f"无法解析为合法 .xlsx 工作簿: {exc}"
    finally:
        if wb is not None:
            try:
                wb.close()
            except OSError as close_exc:
                print(f"WARN: wb.close() failed: {close_exc}", file=sys.stderr)
    return True, ""


def main() -> int:
    parser = argparse.ArgumentParser(description="VAVE P0 input validator with zero-fallback hard blocking")
    parser.add_argument("--input", required=False, default=None, help="Path to RD input xlsx")
    parser.add_argument("--run-dir", required=False, default=None, help="Path to outputs/audit_trail/<run_id>")
    parser.add_argument("--target-assembly", default=None, help="Optional target L1 part_no")
    parser.add_argument("--host-post", default=None, choices=["CE", "VE", "RD"])
    parser.add_argument("--total-cost-anchor", type=float, default=None)
    args = parser.parse_args()

    if args.input and str(args.input).strip():
        try:
            verify_run_path_isolation(args.run_dir or "", args.input, "input")
        except Exception as exc:
            print(f"BLOCKED/ERROR: {exc}")
            return 2

    ok_pre, reason = preflight_check_input(args.input)
    if not ok_pre:
        print(format_usage_guide(reason))
        return 2

    if not args.run_dir or not str(args.run_dir).strip():
        print(format_usage_guide("已识别合法输入工作簿，但缺少运行目录参数 --run-dir（如 outputs/audit_trail/<run_id>）"))
        return 2

    p0_dir = os.path.join(args.run_dir, "P0")
    os.makedirs(p0_dir, exist_ok=True)

    bom_rows, ctx_raw = parse_input_workbook(args.input)
    in_sha = compute_file_sha256(args.input)
    snapshot = {
        "captured_at": _now_iso(),
        "input_path": os.path.abspath(args.input),
        "input_sha256": in_sha,
        "bom_row_count": len(bom_rows),
        "bom_rows": bom_rows,
        "context_raw": ctx_raw,
    }
    with open(os.path.join(p0_dir, "input_snapshot.json"), "w", encoding="utf-8") as fp:
        json.dump(snapshot, fp, ensure_ascii=False, indent=2)

    res = validate_all(
        bom_rows=bom_rows,
        ctx_raw=ctx_raw,
        host_post=args.host_post,
        target_assembly=args.target_assembly,
        cli_anchor=args.total_cost_anchor,
    )
    res["checked_at"] = _now_iso()
    res["input_path"] = os.path.abspath(args.input)
    res["input_sha256"] = in_sha

    with open(os.path.join(p0_dir, "p0_inspection.json"), "w", encoding="utf-8") as fp:
        json.dump(res, fp, ensure_ascii=False, indent=2)

    if res["status"] == "BLOCKED":
        checklist_path = os.path.join(p0_dir, "missing_data_checklist.md")
        write_missing_checklist_md(checklist_path, args.input, res["missing_records"])
        print(
            f"BLOCKED: P0 found {res['missing_count']} missing/invalid records. "
            f"Checklist written to {checklist_path}. Run qa_gate_runner --phase P0 to seal gate_report.json."
        )
        return 2

    print(
        f"PASS: P0 validated target={res['target_assembly']} ({res['analysis_level']}, mode={res['cost_mode']}). "
        f"Ready for qa_gate_runner P0."
    )
    return 0


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
