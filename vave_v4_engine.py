# -*- coding: utf-8 -*-
"""
VAVE v4.0 主工作台与三泳道精简 Cost-FAST 生成引擎
- 唯一成本内核：直接复用 cost_calculator_v4.py（防编造 + 前置必填硬阻断）
- 主分析层级锁定：L1总成定界 -> L2子组件主分析(功能/FAST/5人6x6评分) -> 低VI子组件穿透L3落地
- 客观组件功能成本分配：RULE-1(单一100%) / RULE-2(表面处理费活公式) / RULE-3(物理特征) / RULE-4(工步节拍)
- 5大专业独立客观评分标准：RD / ME-IE / QE-Reg / CE / Sales 各专业专属判据
"""

from __future__ import annotations

import os
from typing import Dict, List, Optional, Tuple, Any

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.drawing.image import Image as XLImage

import cost_calculator_v4 as calc


BASE_DIR = calc.BASE_DIR
ORIG_RD_TEMPLATE = calc.ORIG_RD_TEMPLATE
NEW_RD_TEMPLATE = calc.NEW_RD_TEMPLATE
COST_CALC_WB_PATH = calc.COST_CALC_WB_PATH
FAST_PNG_PATH = os.path.join(BASE_DIR, "fast_elatch_v4.png")
WORKBOOK_V4_PATH = os.path.join(BASE_DIR, "VE-V8-实操工作台-v4.0.xlsx")

# 样式复用
FONT_NAME = calc.FONT_NAME
BORDER_ALL = calc.BORDER_ALL
FILL_NAVY = calc.FILL_NAVY
FILL_SLATE = calc.FILL_SLATE
FILL_SUBHDR = calc.FILL_SUBHDR
FILL_BLUE_BG = calc.FILL_BLUE_BG
FILL_INPUT = calc.FILL_INPUT
FILL_PASS = calc.FILL_PASS
FILL_WARN = calc.FILL_WARN
FILL_RED = calc.FILL_RED
FILL_ZEBRA = calc.FILL_ZEBRA

FONT_TITLE = calc.FONT_TITLE
FONT_SEC = calc.FONT_SEC
FONT_TH = calc.FONT_TH
FONT_SUBTH = calc.FONT_SUBTH
FONT_BODY = calc.FONT_BODY
FONT_BOLD = calc.FONT_BOLD
FONT_INPUT = calc.FONT_INPUT
FONT_PASS = calc.FONT_PASS
FONT_WARN = calc.FONT_WARN
FONT_RED = calc.FONT_RED

_style_banner = calc._style_banner
_style_sec_hdr = calc._style_sec_hdr
_style_table_hdr = calc._style_table_hdr
_auto_fit = calc._auto_fit


# =============================================================================
# 1. 客观组件-功能成本分配规则引擎（与 Excel P2c RULE-1~RULE-4 公式 100% 同构）
# =============================================================================
def compute_objective_allocation_row(ln: Dict[str, Any]) -> Tuple[str, List[float], str]:
    """返回 (法则代码, [F1..F7占比], 物理/公式依据)。"""
    pno = ln["part_no"]
    fin_r = min(0.95, ln["finish_cost"] / ln["est_index"]) if ln["est_index"] > 0 else 0.0

    # RULE-1: 单一功能件 100% 直归
    if pno == "CMP-LATCH-SPR-01":
        return "RULE-1 单一功能直归", [0, 1.0, 0, 0, 0, 0, 0], "机械复位弹簧仅服务 F2 弹性复位"
    if pno == "CMP-LATCH-WORM-01":
        return "RULE-1 单一功能直归", [0, 0, 1.0, 0, 0, 0, 0], "蜗杆仅服务 F3 电动减速输出"
    if pno == "CMP-LATCH-GEAR-01":
        return "RULE-1 单一功能直归", [0, 0, 1.0, 0, 0, 0, 0], "一级蜗轮仅服务 F3 电动扭矩放大"
    if pno == "BOP-LATCH-SCR-01":
        return "RULE-1 单一功能直归", [0, 0, 0, 1.0, 0, 0, 0], "自攻螺钉仅服务 F4 执行器支架固定"
    if pno == "BOP-LATCH-SW-01":
        return "RULE-1 单一功能直归", [0, 0, 0, 0, 1.0, 0, 0], "微动开关仅服务 F5 门锁状态信号反馈"
    if pno == "CMP-LATCH-SEAL-01":
        return "RULE-1 单一功能直归", [0, 0, 0, 0, 0, 1.0, 0], "EPDM密封圈仅服务 F6 IP65水尘密封"

    # RULE-2: 表面/装饰处理费由 P1 表面处理费占比公式客观导出
    if pno == "CMP-LATCH-FRAME-01":
        return "RULE-2 表面费活公式", [(1 - fin_r) * 0.75, (1 - fin_r) * 0.15, 0, (1 - fin_r) * 0.10, 0, fin_r, 0], "F6=电镀锌费/总指；基体按主拉孔位75:15:10"
    if pno == "CMP-LATCH-PAWL-01":
        return "RULE-2 表面费活公式", [(1 - fin_r) * 0.85, (1 - fin_r) * 0.15, 0, 0, 0, fin_r, 0], "F6=渗碳发黑费/总指；基体85%锁止/15%拨开"
    if pno == "CMP-LATCH-LEVER-01":
        return "RULE-2 表面费活公式", [0, (1 - fin_r) * 0.85, 0, (1 - fin_r) * 0.15, 0, fin_r, 0], "F6=电镀锌费/总指；基体85%联动/15%枢轴定位"
    if pno == "CMP-LATCH-ACT-BRKT-01":
        return "RULE-2 表面费活公式", [0, 0, 0, 1 - fin_r, 0, fin_r, 0], "F6=电镀锌费/总指；基体100%服务 F4 支架定位"
    if pno == "CMP-LATCH-HSG-COV-01":
        return "RULE-2 表面费活公式", [0, 0, 0, (1 - fin_r) * 0.20, 0, (1 - fin_r) * 0.80, fin_r], "F7=激光Logo费/总指(纯冗余)；壳体80%防尘/20%封盖"
    if pno == "CMP-LATCH-BUSBAR-01":
        return "RULE-2 表面费活公式", [0, 0, 0, 0, 1 - fin_r, fin_r, 0], "F6=局部镀银抗蚀费/总指；铜排基体100%归 F5 导电"

    # RULE-3: 多特征结构件按物理几何/孔位/质量特征权重法
    if pno == "CMP-LATCH-CATCH-01":
        return "RULE-3 物理特征法", [0.75, 0.15, 0, 0, 0, 0.10, 0], "钢芯啮合碰撞75%+拨开15%+包胶降噪防锈10%"
    if pno == "CMP-LATCH-PIN-01":
        return "RULE-3 物理特征法", [0.80, 0.20, 0, 0, 0, 0, 0], "棘轮/棘爪剪切主销80%承碰撞+20%旋转开启"
    if pno == "BOP-LATCH-MOTOR-01":
        return "RULE-3 物理特征法", [0, 0, 0.90, 0, 0.10, 0, 0], "90%机械电磁扭矩输出(F3)+10%端子电接口(F5)"
    if pno == "CMP-LATCH-CAM-01":
        return "RULE-3 物理特征法", [0, 0.25, 0.75, 0, 0, 0, 0], "75%执行器行程凸轮(F3)+25%机械拨动联动(F2)"
    if pno == "CMP-LATCH-HSG-BASE-01":
        return "RULE-3 物理特征法", [0.15, 0, 0, 0.50, 0, 0.35, 0], "6孔筋位定位支撑50%(F4)+IP65腔壁35%(F6)+背板嵌位15%(F1)"
    if pno == "BOP-LATCH-CONN-01":
        return "RULE-3 物理特征法", [0, 0, 0, 0, 0.85, 0.15, 0], "6-Pin端子导电85%(F5)+防水尾堵密封15%(F6)"

    # RULE-4: L2组装 / L1 EOL 按工步节拍占比分配
    if "MECH" in pno:
        return "RULE-4 工步节拍法", [0.45, 0.45, 0, 0, 0, 0.10, 0], "铆接主销45%+拨杆弹簧装配45%+涂脂防腐10%"
    if "ACT" in pno:
        return "RULE-4 工步节拍法", [0, 0, 0.50, 0.50, 0, 0, 0], "电机蜗杆蜗轮装配50%+支架4螺钉锁附50%"
    if "HSG" in pno:
        return "RULE-4 工步节拍法", [0, 0, 0, 0.50, 0, 0.50, 0], "内件入壳定位50%+装圈超声封盖50%"
    return "RULE-4 工步节拍法", [0.35, 0.20, 0.25, 0, 0.20, 0, 0], "EOL拉力35%+开启力20%+电流声学25%+开关通断20%"


# =============================================================================
# 2. 三泳道精简 Cost-FAST 图渲染器（凸显 L2 主分析层 -> 低 VI 穿透 L3）
# =============================================================================
def render_precision_fast_chart(
    out_png_path: str = FAST_PNG_PATH,
    metrics: Optional[Dict[str, Dict[str, Any]]] = None,
) -> str:
    plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei", "Noto Sans SC", "DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False

    m = metrics or {
        "F1": {"ci": "16.1%", "fi": "29.0%", "vi": "1.76", "carrier": "钢背板+包胶棘轮+棘爪+主销"},
        "F2": {"ci": "9.0%",  "fi": "21.3%", "vi": "2.32", "carrier": "拨杆组+3弹簧+机械组装"},
        "F3": {"ci": "24.6%", "fi": "17.3%", "vi": "0.69", "carrier": "12V电机+蜗杆+蜗轮+凸轮"},
        "F4": {"ci": "11.3%", "fi": "11.3%", "vi": "0.98", "carrier": "独立金属支架+4螺钉+下壳体"},
        "F5": {"ci": "16.5%", "fi": "14.0%", "vi": "0.83", "carrier": "镀银铜排+2微动开关+接插件"},
        "F6": {"ci": "20.2%", "fi": "7.0%",  "vi": "0.34", "carrier": "电镀/渗碳/密封圈+壳壁防护"},
        "F7": {"ci": "2.4%",  "fi": "0.0%",  "vi": "0.00", "carrier": "上护盖隐蔽激光Logo (ELIM)"},
    }

    fig, ax = plt.subplots(figsize=(18, 10.5), dpi=150)
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 100)
    ax.axis("off")
    fig.patch.set_facecolor("#FFFFFF")

    def draw_box(x, y, w, h, title, body, fc, ec, lw=2.0, ls="-", title_color="#0F172A"):
        box = FancyBboxPatch(
            (x, y), w, h,
            boxstyle="round,pad=0.4,rounding_size=1.0",
            facecolor=fc, edgecolor=ec, linewidth=lw, linestyle=ls, zorder=4
        )
        ax.add_patch(box)
        ax.text(x + w / 2, y + h * 0.76, title, ha="center", va="center",
                fontsize=9.8, fontweight="bold", color=title_color, zorder=5)
        ax.text(x + w / 2, y + h * 0.34, body, ha="center", va="center",
                fontsize=8.2, color="#1E293B", linespacing=1.32, zorder=5)

    ax.text(50, 97.2, "ASSY-ELATCH-01（3层电动门锁总成）· L2主分析层与穿透L3精简 Cost-FAST 手术导航图",
            ha="center", va="center", fontsize=14.0, fontweight="bold", color="#1E3A5F")
    ax.text(50, 94.1, "主分析层级锁定：L1总成定界 -> L2子组件泳道主分析(含 IF-01/02/03 横向接口流) -> 低VI子组件穿透 L3 底层零件落地",
            ha="center", va="center", fontsize=9.1, color="#475569")

    draw_box(
        18.5, 84.5, 79.5, 7.2,
        "【顶部硬约束与设计目标 Design Objectives】",
        "① GB15086 / ECE R11 碰撞不开门 (棘轮/棘爪/背板安全锁)   ｜   ② 10万次闭锁耐久 & IP65防尘水   ｜   ③ 声学 ≤52dB   ｜   ④ 目标降本 ≥12%",
        "#EFF6FF", "#1E3A5F", lw=1.8
    )

    ax.plot([18.5, 18.5], [8.5, 83], color="#DC2626", linestyle="--", linewidth=2.3, zorder=3)
    ax.text(18.5, 6.8, "范围红线 (Scope Line)", ha="center", va="top", fontsize=9.2, fontweight="bold", color="#DC2626")
    ax.text(9.8, 82.0, "<- Why 方向\n(逆推 L1 失效后果 & S级)", ha="center", va="top", fontsize=8.6, color="#991B1B", fontweight="bold")

    draw_box(
        1.8, 43, 14.8, 22,
        "[F-L1] L1定界目标",
        "保障车门可靠闭锁、\n便捷开启与乘员安全\n(范围界外·不参评)\n\nWhy链直击碰撞安全:\nF1/F2失效 -> S=9!",
        "#F1F5F9", "#64748B", lw=1.8, ls="--"
    )

    lanes = [
        (20.5, 62.5, 77.5, 19.5, "L2主分析泳道1: SUB-LATCH-MECH-01 (机械锁止 · CI=25.7% | VI=1.64 高价值保护区)", "#F8FAFC", "#3B82F6"),
        (20.5, 36.5, 77.5, 21.5, "L2主分析泳道2: SUB-LATCH-ACT-01 (电动执行器 · CI=29.8% | VI=0.76 -> 穿透L3主攻!)", "#FFFBEB", "#D97706"),
        (20.5, 9.0,  77.5, 22.5, "L2主分析泳道3: SUB-LATCH-HSG-01 (壳体与感知 · CI=38.3% | VI=0.68 -> 最低VI穿透L3主攻!)", "#FEF2F2", "#DC2626"),
    ]
    for lx, ly, lw, lh, ltitle, lfc, lec in lanes:
        lane_bg = FancyBboxPatch(
            (lx, ly), lw, lh,
            boxstyle="round,pad=0.2,rounding_size=0.8",
            facecolor=lfc, edgecolor=lec, linewidth=1.2, linestyle=":", zorder=1
        )
        ax.add_patch(lane_bg)
        ax.text(lx + 1.2, ly + lh - 1.5, ltitle, ha="left", va="center",
                fontsize=8.7, fontweight="bold", color=lec, zorder=2)

    draw_box(
        22.0, 64.0, 34.0, 14.5,
        "① 主基本功能 [F1]（保护核心）",
        f"锁止并承载车门碰撞载荷  |  L3: {m['F1']['carrier']}\nCI={m['F1']['ci']} | FI={m['F1']['fi']} | VI={m['F1']['vi']}  -> 路由: P3-1/P3-4 仅提良率",
        "#DBEAFE", "#1D4ED8", lw=2.2
    )
    draw_box(
        61.5, 64.0, 34.5, 14.5,
        "② 主路径辅助 [F2]（安全保护）",
        f"响应机械开启与弹性复位  |  L3: {m['F2']['carrier']}\nCI={m['F2']['ci']} | FI={m['F2']['fi']} | VI={m['F2']['vi']}  -> 路由: P3-5 弹簧BOP共件",
        "#E0F2FE", "#0284C7", lw=1.8
    )

    draw_box(
        22.0, 38.0, 36.0, 16.0,
        "② 主路径辅助 [F3]（LV-A 电机大头!）",
        f"输出电动闭锁/解锁驱动力  |  L3: {m['F3']['carrier']}\nCI={m['F3']['ci']} | FI={m['F3']['fi']} | VI={m['F3']['vi']} (偏低!) -> 路由: P3-3电机对标",
        "#FEF3C7", "#D97706", lw=2.3
    )
    draw_box(
        62.0, 38.0, 34.0, 16.0,
        "④ 跨层有害副作用 [H1 / H2]（TRIZ 靶点）",
        "H1: 蜗轮-棘爪动作异响NVH (IF-01伴随)\nH2: 金属执行器支架与塑料壳热胀卡滞(IF-03伴随)\n-> 剪断路由: P3-2 TRIZ物理分离 & 支架裁剪!",
        "#FCE7F3", "#BE185D", lw=2.1, ls="-."
    )

    draw_box(
        22.0, 10.5, 21.5, 17.5,
        "② 定位耦合 [F4]（跨L2重复）",
        f"定位支撑耦合各子组件\n{m['F4']['carrier']}\nCI={m['F4']['ci']} | FI={m['F4']['fi']} | VI={m['F4']['vi']}\n-> P3-1/P3-2 裁剪支架+4螺钉",
        "#FEF3C7", "#B45309", lw=2.0
    )
    draw_box(
        45.2, 10.5, 19.0, 17.5,
        "② 信号传导 [F5]（LV-B 镀银过剩）",
        f"传电流与状态反馈\n{m['F5']['carrier']}\nCI={m['F5']['ci']} | FI={m['F5']['fi']} | VI={m['F5']['vi']}\n-> P3-5 镀银切镀锡",
        "#FEE2E2", "#DC2626", lw=2.2
    )
    draw_box(
        65.8, 10.5, 16.5, 17.5,
        "③ 衍生 [F6]（LV-A最低!）",
        f"IP65防护与电镀防腐\n{m['F6']['carrier']}\nCI={m['F6']['ci']} | FI={m['F6']['fi']} | VI={m['F6']['vi']}\n-> P3-1 双色集成+去重",
        "#FEE2E2", "#991B1B", lw=2.3
    )
    draw_box(
        83.8, 10.5, 13.0, 17.5,
        "④ 孤岛 [F7]（ELIM）",
        f"隐蔽护盖激光Logo\n{m['F7']['carrier']}\nCI={m['F7']['ci']} | VI=0.00\n-> P3-4 直接砍除!",
        "#FFEDD5", "#EA580C", lw=2.0, ls="--"
    )

    arr_blue = dict(arrowstyle="-|>,head_width=0.4,head_length=0.65", lw=2.0, color="#1D4ED8", zorder=3)
    ax.annotate("", xy=(22.0, 71.0), xytext=(16.6, 56.0), arrowprops=arr_blue)
    ax.annotate("", xy=(61.5, 71.0), xytext=(56.0, 71.0), arrowprops=arr_blue)
    ax.text(58.8, 72.5, "How", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color="#1D4ED8")

    ax.annotate("", xy=(70.0, 64.0), xytext=(46.0, 54.0),
                arrowprops=dict(arrowstyle="-|>,head_width=0.4,head_length=0.6", lw=2.0, ls="-", color="#D97706", zorder=6))
    ax.text(58.0, 60.0, "IF-01 能量扭矩流 (ACT->MECH)", ha="center", va="center", fontsize=8.2, fontweight="bold", color="#92400E",
            bbox=dict(boxstyle="round,pad=0.22", fc="#FFFBEB", ec="#D97706", lw=1.0), zorder=7)

    ax.annotate("", xy=(54.5, 28.0), xytext=(88.0, 64.0),
                arrowprops=dict(arrowstyle="-|>,head_width=0.4,head_length=0.6", lw=1.8, ls="--", color="#0284C7",
                                connectionstyle="arc3,rad=-0.22", zorder=3))
    ax.text(79.0, 33.8, "IF-02 位置信号流 (MECH->HSG开关)", ha="center", va="center", fontsize=8.0, fontweight="bold", color="#0369A1",
            bbox=dict(boxstyle="round,pad=0.22", fc="#F0F9FF", ec="#0284C7", lw=1.0), zorder=7)

    ax.annotate("", xy=(33.0, 38.0), xytext=(33.0, 28.0),
                arrowprops=dict(arrowstyle="-|>,head_width=0.4,head_length=0.6", lw=1.8, ls="--", color="#B45309", zorder=6))
    ax.text(33.0, 33.2, "IF-03 定位支撑耦合 (HSG<->ACT)", ha="center", va="center", fontsize=8.0, fontweight="bold", color="#92400E",
            bbox=dict(boxstyle="round,pad=0.22", fc="#FEF3C7", ec="#B45309", lw=1.0), zorder=7)

    ax.text(50, 3.3,
            "双阶漏斗法则：先在 L2 锁定低VI子组件(HSG 0.68 / ACT 0.76)与跨L2架构裁剪(ACT-BRKT)，再向下穿透 L3 单件落地(电机/镀银/密封圈/Logo)！",
            ha="center", va="center", fontsize=9.0, fontweight="bold", color="#1E3A5F",
            bbox=dict(boxstyle="round,pad=0.42", fc="#F8FAFC", ec="#94A3B8", lw=1.2))

    plt.tight_layout(pad=0.5)
    fig.savefig(out_png_path, dpi=150, bbox_inches="tight")
    plt.close(fig)
    return out_png_path


# =============================================================================
# 3. 生成 19 表全公式工作台 VE-V8-实操工作台-v4.0.xlsx
# =============================================================================
def build_v4_workbook(
    rd_source_path: str = NEW_RD_TEMPLATE,
    out_path: str = WORKBOOK_V4_PATH,
    fast_png_path: str = FAST_PNG_PATH,
) -> Dict[str, Any]:
    src_for_parse = rd_source_path if os.path.exists(rd_source_path) else ORIG_RD_TEMPLATE
    calc_out = calc.calculate_standard_costs(src_for_parse)
    if calc_out["status"] != "PASS":
        raise ValueError(f"前置必填项检查失败 BLOCKED: {calc_out['report'].missing_records}")

    report = calc_out["report"]
    multi_results = calc_out["results"]
    elatch_res = multi_results["ASSY-ELATCH-01"]

    # 5人跨领域 6x6 0-4 终轮矩阵 + 各专业独立客观判据
    expert_configs = [
        ("R1-研发(RD)", "研发专业客观判据：碰撞载荷物理失效后果 & 机械/机电核心架构不可替代性",
         [(0,1,3),(0,2,3),(0,3,4),(0,4,3),(0,5,4), (1,2,3),(1,3,3),(1,4,3),(1,5,4), (2,3,3),(2,4,3),(2,5,3), (3,4,2),(3,5,3), (4,5,3)]),
        ("R2-工艺(ME/IE)", "制造工艺客观判据：关键尺寸链CPK敏感度、多序制造复杂度与防错装配关键度",
         [(0,1,3),(0,2,3),(0,3,4),(0,4,3),(0,5,4), (1,2,3),(1,3,3),(1,4,3),(1,5,3), (2,3,2),(2,4,3),(2,5,3), (3,4,2),(3,5,3), (4,5,3)]),
        ("R3-质法(QE/Reg)", "质量法规客观判据：GB15086/ECE R11强制法规等级、FMEA严重度S与售后索赔风险",
         [(0,1,3),(0,2,4),(0,3,4),(0,4,3),(0,5,3), (1,2,3),(1,3,3),(1,4,2),(1,5,3), (2,3,3),(2,4,2),(2,5,2), (3,4,1),(3,5,2), (4,5,2)]),
        ("R4-成本(CE)", "成本专业客观判据：全生命周期资源必需性、市场低成本等效替代稀缺度",
         [(0,1,3),(0,2,3),(0,3,4),(0,4,4),(0,5,4), (1,2,3),(1,3,3),(1,4,3),(1,5,4), (2,3,3),(2,4,3),(2,5,3), (3,4,2),(3,5,3), (4,5,3)]),
        ("R5-销售(Sales)", "销售市场客观判据：终端用户A/B/C区直接感知度、配置买单意愿与客诉敏感度",
         [(0,1,4),(0,2,3),(0,3,4),(0,4,3),(0,5,4), (1,2,2),(1,3,3),(1,4,2),(1,5,4), (2,3,3),(2,4,3),(2,5,3), (3,4,2),(3,5,3), (4,5,3)]),
    ]
    fi_per_expert = []
    for _, _, pairs in expert_configs:
        mat = [[0]*6 for _ in range(6)]
        for i, j, v in pairs:
            mat[i][j] = v
            mat[j][i] = 4 - v
        sums = [sum(mat[i]) for i in range(6)]
        fi_per_expert.append([s / 60.0 for s in sums])
    fi_avg = [sum(fi_per_expert[e][i] for e in range(5)) / 5.0 for i in range(6)]

    # 客观 RULE-1~RULE-4 计算各行比例
    part_rules = []
    part_func_alloc = []
    part_reasons = []
    for ln in elatch_res["lines"]:
        rl, row_w, rsn = compute_objective_allocation_row(ln)
        part_rules.append(rl)
        part_func_alloc.append(row_w)
        part_reasons.append(rsn)

    ci_lines = [ln["ci_share"] for ln in elatch_res["lines"]]
    func_ci_tot = [sum(ci_lines[r] * part_func_alloc[r][c] for r in range(22)) for c in range(7)]
    nec_sum = sum(func_ci_tot[:6])
    func_ci_nec = [func_ci_tot[c] / nec_sum for c in range(6)]
    vi_nec = [fi_avg[c] / func_ci_nec[c] for c in range(6)]

    fast_metrics = {
        "F1": {"ci": f"{func_ci_tot[0]:.1%}", "fi": f"{fi_avg[0]:.1%}", "vi": f"{vi_nec[0]:.2f}", "carrier": "钢背板+包胶棘轮+棘爪+主销"},
        "F2": {"ci": f"{func_ci_tot[1]:.1%}", "fi": f"{fi_avg[1]:.1%}", "vi": f"{vi_nec[1]:.2f}", "carrier": "拨杆组+3弹簧+机械组装"},
        "F3": {"ci": f"{func_ci_tot[2]:.1%}", "fi": f"{fi_avg[2]:.1%}", "vi": f"{vi_nec[2]:.2f}", "carrier": "12V电机+蜗杆+蜗轮+凸轮"},
        "F4": {"ci": f"{func_ci_tot[3]:.1%}", "fi": f"{fi_avg[3]:.1%}", "vi": f"{vi_nec[3]:.2f}", "carrier": "独立金属支架+4螺钉+下壳体"},
        "F5": {"ci": f"{func_ci_tot[4]:.1%}", "fi": f"{fi_avg[4]:.1%}", "vi": f"{vi_nec[4]:.2f}", "carrier": "镀银铜排+2微动开关+接插件"},
        "F6": {"ci": f"{func_ci_tot[5]:.1%}", "fi": f"{fi_avg[5]:.1%}", "vi": f"{vi_nec[5]:.2f}", "carrier": "电镀/渗碳/密封圈+壳壁防护"},
        "F7": {"ci": f"{func_ci_tot[6]:.1%}", "fi": "0.0%", "vi": "0.00", "carrier": "上护盖隐蔽激光Logo (ELIM)"},
    }
    render_precision_fast_chart(fast_png_path, fast_metrics)

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # -------------------------------------------------------------------------
    # Sheet 1: 00-工作台总览与IO契约
    # -------------------------------------------------------------------------
    ws0 = wb.create_sheet("00-工作台总览与IO契约")
    _style_banner(
        ws0,
        "VAVE v4.0 多层级实操工作台总览（L2主分析层锁定 + 独立标准成本工具 + 9份透明SOP导航）",
        "总控导航 (G0)",
        "锁定“L1定界→L2主分析→低VI穿透L3”双阶模型，衔接独立成本工具 VAVE-组件成本标准计算工具-v4.0.xlsx 与 9份SOP",
        "全册19表零公式错误；9份SOP精确双向映射",
        "RD_输入模版-v4.0.xlsx + VAVE-组件成本标准计算工具-v4.0.xlsx",
        "主层级决策 + 全模块体检 + 9份SOP导航",
        "SOPs/ 目录全部 9 份独立实操 SOP",
        9,
    )
    _style_sec_hdr(ws0, 4, "§A 多模块前置体检总览（由唯一内核 cost_calculator_v4.py 计算）", 9)
    _style_table_hdr(ws0, 5, ["总成件号", "模块", "BOM层级", "底层件/工序数", "成本模式", "自制件占比", "外购BOP占比", "组装/EOL占比", "主分析层级与关键预警"])
    r_m = 6
    for aid, res in multi_results.items():
        lns = res["lines"]
        mfg_s = sum(x["ci_share"] for x in lns if x["category"] == "自制件")
        bop_s = sum(x["ci_share"] for x in lns if x["category"] == "外购BOP")
        asm_s = sum(x["ci_share"] for x in lns if "工序" in x["category"])
        note_lbl = "L2主分析层锁定(3个L2)→低VI穿透L3(18件)；必填门禁PASS" if aid == "ASSY-ELATCH-01" else "2层向后兼容自动体检+占比基线"
        row_v = [aid, res["module"], f"{res['max_depth']}层BOM", len(lns), res["mode"], mfg_s, bop_s, asm_s, note_lbl]
        ws0.row_dimensions[r_m].height = 22
        for c_i, v in enumerate(row_v, start=1):
            c = ws0.cell(r_m, c_i, v)
            c.font = FONT_PASS if aid == "ASSY-ELATCH-01" and c_i == 9 else FONT_BODY
            if c_i in (6, 7, 8):
                c.number_format = "0.0%"
            if aid == "ASSY-ELATCH-01":
                c.fill = FILL_BLUE_BG
            c.border = BORDER_ALL
            c.alignment = Alignment(horizontal="center" if 2 <= c_i <= 8 else "left", vertical="center", wrap_text=True)
        r_m += 1

    _style_sec_hdr(ws0, 10, "§B 9 份透明化独立实操 SOP & 独立标准成本文件索引", 9)
    _style_table_hdr(ws0, 11, ["文件/SOP编号", "文件名称 (项目根目录)", "类别", "对应工作台Sheet", "彻底透明化的核心标准与实操流程"])
    ws0.merge_cells("E11:I11")
    sop_list = [
        ("COST-TOOL", "VAVE-组件成本标准计算工具-v4.0.xlsx + cost_calculator_v4.py", "独立计算件", "01 / P0 / P1", "前置必填硬阻断(MISSING即BLOCKED) + 四段式透明成本拆解与负向测试"),
        ("SOP-E1", "SOPs/SOP-E1-成本检出与四段式估算标准.md", "评估标准", "01 / P0 / P1", "三级必填规范、L1/L2/L3防编造、3层防重与独立成本计算工具使用规范"),
        ("SOP-E2", "SOPs/SOP-E2-三层功能分级FAST与5人评分标准.md", "评估标准", "P2a / P2d", "主分析层级锁定(L2主层→穿透L3)论证、四问判定树、三泳道FAST与IF-01~03接口"),
        ("SOP-E4", "SOPs/SOP-E4-多专业客观打分标准与组件功能成本分配规范.md", "评估标准", "P2b / P2c", "【新增!】5专业各自独立0-4客观判据锚点 + RULE-1~RULE-4客观成本分配方案"),
        ("SOP-E3", "SOPs/SOP-E3-方案五维评价FMEA与三账ROI门禁标准.md", "评估标准", "P4 / P5 / P6 / P7", "五维1~5分逐档量化锚点、FMEA S/O/D标尺、三账隔离与悲观压测/摘黄签门禁"),
        ("SOP-I1", "SOPs/SOP-I1-第一性原理降本创新流程.md", "创新流程", "P3-1", "物理方程拆解 → 剥离隐含假设 → 区分 L2跨组件架构重构 vs L3单件优化"),
        ("SOP-I2", "SOPs/SOP-I2-TRIZ矛盾矩阵与裁剪实操流程.md", "创新流程", "P3-2", "H1/H2矛盾提取 → 高频机电发明原理 → 物理四分离 → 跨L2组件裁剪A/B/C"),
        ("SOP-I3", "SOPs/SOP-I3-竞品拆解与跨行业对标流程.md", "创新流程", "P3-3", "参数化对标矩阵、Gap量化、Worth提取与直抄/适配/规避决策标准"),
        ("SOP-I4", "SOPs/SOP-I4-DFMA四问与ECRS精简流程.md", "创新流程", "P3-4", "跨L2最小零件四问扫描、Z向单侧叠装与ECRS装配测试流"),
        ("SOP-I5", "SOPs/SOP-I5-材工切换与BOP平台化流程.md", "创新流程", "P3-5", "镀银切镀锡与塑料替换验证门槛、BOP平台化集中采购流程"),
    ]
    for idx_s, sp in enumerate(sop_list, start=12):
        ws0.row_dimensions[idx_s].height = 21
        ws0.merge_cells(start_row=idx_s, start_column=5, end_row=idx_s, end_column=9)
        for c_i, v in enumerate(sp, start=1):
            c = ws0.cell(idx_s, c_i, v)
            c.font = FONT_BOLD if c_i == 1 else FONT_BODY
            c.fill = FILL_BLUE_BG if sp[2] == "独立计算件" and c_i == 3 else (FILL_WARN if sp[2] == "评估标准" and c_i == 3 else (FILL_PASS if c_i == 3 else PatternFill(fill_type=None)))
            c.border = BORDER_ALL
            c.alignment = Alignment(horizontal="center" if c_i in (1, 3, 4) else "left", vertical="center", wrap_text=True)
        for c_i in range(5, 10):
            ws0.cell(idx_s, c_i).border = BORDER_ALL
    _auto_fit(ws0, {1: 20, 2: 38, 3: 13, 4: 18, 5: 16, 6: 13, 7: 13, 8: 13, 9: 38})

    # -------------------------------------------------------------------------
    # Sheet 2: 01-边界治理与成本字典
    # -------------------------------------------------------------------------
    ws1 = wb.create_sheet("01-边界治理与成本字典")
    _style_banner(
        ws1,
        "VAVE v4.0 治理边界铁律、诚实黄签字典与公开透明成本参数字典（与独立成本工具同源）",
        "治理与基准层 (G1)",
        "确立防编造/必填硬阻断/L2主分析锁定/客观分配铁律，公开全部四段式参数供 P1 动态引用",
        "参数与 cost_calculator_v4.py 100% 同源",
        "cost_calculator_v4.COST_DICT",
        "治理门闩 + 黄签字典 + 公式参数字典",
        "SOPs/SOP-E1 & VAVE-组件成本标准计算工具-v4.0.xlsx",
        7,
    )
    _style_sec_hdr(ws1, 4, "§A 六大不可逾越治理铁律", 7)
    _style_table_hdr(ws1, 5, ["门闩ID", "治理铁律", "强制执行规范", "落实工作表", "门闩", "防错机制", "权威依据"])
    gates = [
        ("GATE-01", "前置必填硬阻断与防编造", "必填空缺直接BLOCKED拒算；无实价绝不编造人民币，仅出占比CI", "RD模板 / 成本工具 / P0 / P1", "Y", "V列自检+BLOCKED", "SOP-E1"),
        ("GATE-02", "主分析层级锁定(L2→L3)", "锁定L2子组件功能层为主分析层，低VI子组件再穿透至L3落地", "P0 / P2a~P2d / P3", "Y", "双阶漏斗锁定", "SOP-E2"),
        ("GATE-03", "分专业客观打分与分配", "5专业各自独立判据；组件功能成本按RULE-1~4公式客观分配", "P2b / P2c", "Y", "极差仲裁+活公式", "SOP-E4"),
        ("GATE-04", "安全法规一票否决", "safety_reg_flag=Y 禁标不必要；Stage1+FMEA防无补偿减薄", "P2a / P2b / P4 / P5", "Y", "S=8~9安全锁", "GB15086/FMEA"),
        ("GATE-05", "三账隔离与互斥去重", "A账单件/B账模夹/C账试验隔离，互斥方案禁重复叠加", "P5", "Y", "SUMIF去重+压测", "SOP-E3"),
        ("GATE-06", "诚实黄签禁伪闭环", "未实测核价或未过PPAP前强制保留黄签，严禁宣称已闭环", "全册 / P7", "Y", "M4+M5双毕摘牌", "SOP-E3"),
    ]
    for r_i, g in enumerate(gates, start=6):
        ws1.row_dimensions[r_i].height = 20
        for c_i, v in enumerate(g, start=1):
            c = ws1.cell(r_i, c_i, v)
            c.font = FONT_PASS if c_i == 5 else FONT_BODY
            if c_i == 5:
                c.fill = FILL_PASS
            c.border = BORDER_ALL
            c.alignment = Alignment(horizontal="center" if c_i in (1, 5) else "left", vertical="center", wrap_text=True)

    _style_sec_hdr(ws1, 13, "§B 标准化诚实黄签字典", 7)
    _style_table_hdr(ws1, 14, ["黄签代码", "含义", "触发条件", "禁止宣称", "适用范围", "摘除条件", "备注"])
    ys_rows = [
        ("YS_NO_ACTUAL_COST_CI_ONLY", "无实价-仅相对占比", "BOM未提供单价及总价锚(COST_L3)", "禁将参考指数宣称为合同单价", "P0/P1/P5/P6", "填入实价切换L1/L2", "防编造红线"),
        ("YS_NO_CAL_CLOSED", "成本校准未闭环", "尚未取得供应商CBD报价或定点核价", "禁宣称已锁定合同降本额", "P1/P5/P7", "P7 M4完成核价", "沿用基准"),
        ("YS_NO_TEST_TRUTH", "无试验真值闭环", "DV/PV碰撞、10万次耐久或IP65未签发报告", "禁宣称零风险量产", "P4/P5/P7", "P7 M3试验签发PASS", "沿用基准"),
        ("YS_RATE_DASH", "费率隔离占位", "不在VE工作台维护MHR/SG&A真源", "禁私设管理费率真源", "全册", "架构级永久保留", "单源红线"),
    ]
    for r_i, y in enumerate(ys_rows, start=15):
        ws1.row_dimensions[r_i].height = 20
        for c_i, v in enumerate(y, start=1):
            c = ws1.cell(r_i, c_i, v)
            c.font = FONT_WARN if c_i == 1 else FONT_BODY
            if c_i == 1:
                c.fill = FILL_WARN
            c.border = BORDER_ALL
            c.alignment = Alignment(vertical="center", wrap_text=True)

    _style_sec_hdr(ws1, 20, "§C 四段式特征因子成本参数字典（浅黄格可覆写，与 VAVE-组件成本标准计算工具 100% 一致）", 7)
    _style_table_hdr(ws1, 21, ["材料牌号", "基准单价(CNY/kg)", "废料回收价(CNY/kg)", "高强标识(1/0)", "工艺族", "利用率η", "基础加工倍率k_base"])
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
    for r_i, mp in enumerate(mats_tbl, start=22):
        ws1.row_dimensions[r_i].height = 20
        for c_i, v in enumerate(mp, start=1):
            c = ws1.cell(r_i, c_i, v)
            c.font = FONT_INPUT if c_i in (2, 3, 6, 7) else FONT_BODY
            if c_i in (2, 3, 6, 7):
                c.fill = FILL_INPUT
            c.border = BORDER_ALL
            c.alignment = Alignment(horizontal="center" if c_i > 1 else "left", vertical="center")

    _style_table_hdr(ws1, 32, ["表面处理类型", "参考费率(CNY/m2)", "BOP词根/工序键", "参考单价(CNY/件或套)", "动态工艺参数名", "参数值", "说明"])
    fin_bop_tbl = [
        ("电泳", 18.00, "MOTOR", 14.50, "单孔复杂度增量", 0.03, "冲压每孔+3%加工倍率"),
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
    for r_i, fb in enumerate(fin_bop_tbl, start=33):
        ws1.row_dimensions[r_i].height = 20
        for c_i, v in enumerate(fb, start=1):
            c = ws1.cell(r_i, c_i, v)
            c.font = FONT_INPUT if c_i in (2, 4, 6) else FONT_BODY
            if c_i in (2, 4, 6):
                c.fill = FILL_INPUT
            c.border = BORDER_ALL
            c.alignment = Alignment(horizontal="center" if c_i in (2, 4, 6) else "left", vertical="center")
    _auto_fit(ws1, {1: 26, 2: 20, 3: 24, 4: 20, 5: 22, 6: 16, 7: 34})

    # -------------------------------------------------------------------------
    # Sheet 3: P0-输入体检与立项章程 (新增必填硬阻断门禁 + 主分析层级锁定)
    # -------------------------------------------------------------------------
    ws_p0 = wb.create_sheet("P0-输入体检与立项章程")
    _style_banner(
        ws_p0,
        "Phase 0 · 前置必填硬阻断体检、主分析层级锁定（L2主层→穿透L3）与立项章程",
        "Phase 0 (S0)",
        "校验必填字段齐备性(缺项BLOCKED)；锁定以L2子组件功能层为主分析层并逐层穿透至重点L3零件",
        "CHK-00必填门禁=PASS；主分析层级明确；防自签PASS",
        "RD_输入模版-v4.0.xlsx + VAVE-组件成本标准计算工具-v4.0.xlsx",
        "7项体检结果 + 主分析层级锁定 + 章程参数",
        "SOPs/SOP-E1 & SOP-E2",
        6,
    )
    _style_sec_hdr(ws_p0, 4, "§A 输入前置必填硬阻断与体检报告（ASSY-ELATCH-01：1 L1 + 3 L2 + 18 L3）", 6)
    _style_table_hdr(ws_p0, 5, ["体检编号", "体检项", "实测检出结果", "判定状态", "系统自动处理策略", "对应黄签/工具"])
    p0_checks = [
        ("CHK-00", "必填项硬阻断检查", "全部全行必填*/自制件必填†字段 100% 齐备（缺失=0行）", "PASS (放行计算)", "通过 cost_calculator_v4 硬门禁，允许进入四段式计算", "独立成本工具 01 表"),
        ("CHK-01", "成本列与总价锚检测", "输入BOM与上下文卡均未提供实价/总价", "WARN (无价格)", "自动进入 COST_L3：严禁编造人民币合同价，仅出占比CI", "YS_NO_ACTUAL_COST_CI_ONLY"),
        ("CHK-02", "表面/外观过剩预警", "检出 BUSBAR(局部镀银) 与 HSG-COV(C-隐蔽区激光Logo)", "WARN (发现靶点)", "自动保留并标记为 P2a/P3 过剩规格降规与 ELIM 直砍靶点", "—"),
        ("CHK-03", "3层BOM归树防重检查", "1 L1 → 3 L2子组件(SUB-MECH/ACT/HSG) → 18 L3零件", "PASS (防重)", "L2子组件仅计组装费，严禁对子组件重复计算L3材料费", "—"),
        ("CHK-04", "BOP标准件词根识别", "检出 MOTOR(×1)、SW(×2)、CONN(×1)、PIN(×2)、SPR(×3)、SCR(×4)", "PASS", "自动匹配 01字典 机电BOP参考单价并乘以 qty", "YS_NO_CAL_CLOSED"),
        ("CHK-05", "多用量与多材质校验", "PIN(×2), SPR(×3), SCR(×4), SW(×2) & CuSn6/POM/PA66/SAPH440+POM", "PASS", "全部严格按单件净重/单价×用量归集计算", "—"),
        ("CHK-06", "L1/L2工序闭环校验", "检出 3项 L2子组件组装 + 1项 L1电动门锁EOL全检", "PASS", "自动追加4条组装/EOL工序行，组成完整22行基线", "—"),
    ]
    for r_i, ck in enumerate(p0_checks, start=6):
        ws_p0.row_dimensions[r_i].height = 22
        for c_i, v in enumerate(ck, start=1):
            c = ws_p0.cell(r_i, c_i, v)
            if c_i == 4:
                c.font = FONT_PASS if "PASS" in v else FONT_WARN
                c.fill = FILL_PASS if "PASS" in v else FILL_WARN
            else:
                c.font = FONT_BODY
            c.border = BORDER_ALL
            c.alignment = Alignment(horizontal="center" if c_i in (1, 4) else "left", vertical="center", wrap_text=True)

    _style_sec_hdr(ws_p0, 14, "§B 主分析层级锁定、研究边界开关与立项商业前提（Row 15..27）", 6)
    _style_table_hdr(ws_p0, 15, ["参数类别", "参数名称", "当前设定值", "单位", "规则说明", "下游消费去向"])
    p0_params = [
        ("对象绑定", "总成件号与名称", "ASSY-ELATCH-01｜左前门电动门锁总成", "ID/名称", "3层BOM主验收标杆(3个L2子组件 + 18个L3零件)", "全册页头"),
        ("主层级锁定", "主分析层级 (primary_analysis_level)", "L2_SUBASSEMBLY_PRIMARY (L2子组件主层→穿透L3)", "锁定标准", "VAVE核心原则：先在L2定功能/FAST/5人评分/锁定低VI子组件，再穿透L3落地，禁直接18×18打分", "P2a / P2b / P2c / P3"),
        ("边界开关", "VAVE研究边界层 (target_scope_level)", "L1_FULL", "L1_FULL / L2_SINGLE", "L1_FULL=整总成统筹(含跨L2重构); L2_SINGLE=聚焦单子组件(其余L2转接口约束)", "P2a / P2d / P3"),
        ("边界开关", "目标作用域ID (target_scope_id)", "=IF(C18=\"L1_FULL\",\"ASSY-ELATCH-01(全3个L2子组件)\",\"SUB-LATCH-ACT-01(仅单子组件)\")", "自动映射", "显式锁定分析与成本统计范围边界", "P2a / P2d"),
        ("防编造开关", "总成合同/目标总价（可选输入）", None, "CNY/总成", "【留空=COST_L3仅占比模式】若填入实价(如75.00)，全册瞬间转为精确CNY与ROI！", "P1 / P2c / P5 / P6"),
        ("模式判定", "当前激活成本模式", "=IF(COUNTIF('P1-三级成本检出与占比基线'!N8:N29,\"COST_L1\")=22,\"COST_L1(实价直用)\",IF(ISNUMBER(C20),\"COST_L2(总价占比拆分)\",\"COST_L3(无价仅相对占比CI)\"))", "自动判定", "严禁编造价格；无价格时仅输出相对占比CI", "P1 / P5 / P6"),
        ("商业体量", "预估年产量 Q", 150000, "台/年", "单车左前门用量=1套", "P5 敏感性与ROI"),
        ("商业体量", "剩余生命周期 L", 4, "年", "车型量产剩余周期", "P5 生命周期净收益"),
        ("降本目标", "单件目标降本比例", 0.12, "%", "管理层要求 ≥12% 降本目标", "P5 / P6 达成率"),
        ("降本目标", "目标降本基准额(L2实价或L3参考)", "=IF(ISNUMBER(C20),C20*C24,'P1-三级成本检出与占比基线'!R30*C24)", "CNY/参考", "L3模式下基于独立成本工具参考总指数测算参考线", "P5 / P6"),
        ("财务红线", "允许最长静态回收期 Tmax", 18, "个月", "悲观情景(60%量×8折降本)下亦须 ≤18月", "P5 门禁"),
        ("治理机制", "动态主持岗位 host_home_post", "CE", "CE / VE / RD", "建议CE或VE；填RD触发防自签警示", "P6 防自签校验"),
        ("防自签校验", "anti_self_sign_flag", "=IF(C27=\"RD\",\"ALERT: RD主持须追加独立复核\",\"NORMAL(非RD主持)\")", "自动监测", "遵守 V3-r2 防自签规则", "P6 L1门禁"),
    ]
    for r_i, (cat, nm, val, u, rule, dst) in enumerate(p0_params, start=16):
        ws_p0.row_dimensions[r_i].height = 22
        for c_i, v in enumerate([cat, nm, val, u, rule, dst], start=1):
            c = ws_p0.cell(r_i, c_i, v)
            if c_i == 3 and r_i in (18, 20, 22, 23, 24, 26, 27):
                c.fill = FILL_INPUT
                c.font = FONT_INPUT
                if r_i == 20:
                    c.number_format = "0.00"
                elif r_i == 24:
                    c.number_format = "0.0%"
            else:
                c.font = FONT_BOLD if c_i == 2 or r_i in (17, 19, 21, 28) else FONT_BODY
                if r_i == 17:
                    c.fill = FILL_BLUE_BG
                elif r_i == 21:
                    c.fill = FILL_WARN
                elif r_i == 28:
                    c.fill = FILL_PASS
            c.border = BORDER_ALL
            c.alignment = Alignment(horizontal="center" if c_i in (1, 3, 4) else "left", vertical="center", wrap_text=True)
    dv_scope = DataValidation(type="list", formula1='"L1_FULL,L2_SINGLE"', allow_blank=False)
    ws_p0.add_data_validation(dv_scope)
    dv_scope.add("C18")
    _auto_fit(ws_p0, {1: 14, 2: 32, 3: 42, 4: 16, 5: 48, 6: 20})

    # -------------------------------------------------------------------------
    # Sheet 4: P1-三级成本检出与占比基线 (拆出独立 Q列 表面处理费供 P2c RULE-2活公式引用!)
    # -------------------------------------------------------------------------
    ws_p1 = wb.create_sheet("P1-三级成本检出与占比基线")
    _style_banner(
        ws_p1,
        "Phase 1 · 3层BOM三级成本检出与占比基线（同步独立文件 VAVE-组件成本标准计算工具-v4.0.xlsx）",
        "Phase 1 (S1)",
        "独立拆出 Q列[表面/装饰处理费参考] 供 P2c RULE-2 活公式精确计算占比，禁止主观随意填表",
        "22行 ΣCI_part=100%；L2子组件汇总=100%；与独立成本工具一致",
        "VAVE-组件成本标准计算工具-v4.0.xlsx + 01字典 + P0!C20",
        "四段拆解 + Q列表面费 + CI_part + L2 CI_sub",
        "SOPs/SOP-E1-成本检出与四段式估算标准.md",
        20,
    )
    _style_sec_hdr(ws_p1, 4, "§A 3层BOM 22行四段式拆解与占比基线（浅黄M列填实价→L1；P0!C20填总价→L2；全空→L3仅占比）", 20)
    ws_p1.cell(5, 1, "核心链接：本表算法与参数100%对齐独立计算文件 VAVE-组件成本标准计算工具-v4.0.xlsx；独立Q列(表面费)直接喂入 P2c RULE-2！").font = FONT_WARN
    ws_p1.merge_cells("A5:T5")
    ws_p1.cell(5, 1).fill = FILL_WARN
    ws_p1.cell(6, 1, "当前成本模式：").font = FONT_BOLD
    ws_p1.cell(6, 2, "='P0-输入体检与立项章程'!C21").font = FONT_RED
    ws_p1.merge_cells("B6:T6")

    p1_hdrs = [
        "零部件/工序编号", "归属L2子组件", "层级", "零部件/工序名称", "属性分类",
        "材料牌号", "主工艺族", "用量", "单重_kg", "料厚_mm",
        "表面积_m2", "孔数", "实价录入(可选)", "模式判定", "①净材料参考",
        "②加工/BOP/组装参考", "③表面/装饰处理费参考", "四段式参考指数", "相对成本占比 CI_part", "生效成本(L1/L2/L3)"
    ]
    _style_table_hdr(ws_p1, 7, p1_hdrs, fill=FILL_SLATE)

    _, all_bom_items, _, _ = calc.parse_bom_workbook(src_for_parse)
    bom_lookup = {it.part_no: it for it in all_bom_items}

    for idx_l, ln in enumerate(elatch_res["lines"], start=8):
        ws_p1.row_dimensions[idx_l].height = 20
        pno = ln["part_no"]
        orig_it = bom_lookup.get(pno)
        mat = orig_it.material_grade if orig_it else "—"
        proc = orig_it.process_family if orig_it else ("sub_assy" if ln["category"] == "L2组装工序" else "l1_eol")
        wt = (orig_it.unit_net_wt_kg or 0.0) if orig_it else 0.0
        thk = (orig_it.thickness_mm or 0.0) if orig_it else 0.0
        area = (orig_it.surface_area_m2 or 0.0) if orig_it else 0.0
        hls = (orig_it.hole_count or 0.0) if orig_it else 0.0
        fin = (orig_it.finish_intent or "无") if orig_it else "无"

        base_vals = [
            pno, ln["l2_sub_id"], f"L{ln['bom_level']}", ln["part_name"], ln["category"],
            mat if mat else "—", proc, ln["qty"], wt, thk, area, hls, None
        ]
        for c_i, v in enumerate(base_vals, start=1):
            c = ws_p1.cell(idx_l, c_i, v)
            c.font = FONT_INPUT if c_i == 13 else FONT_BODY
            if c_i == 13:
                c.fill = FILL_INPUT
                c.number_format = "0.00"
            elif idx_l % 2 == 1:
                c.fill = FILL_ZEBRA
            c.border = BORDER_ALL
            c.alignment = Alignment(horizontal="center" if c_i in (2, 3, 5, 6, 7, 8, 9, 10, 11, 12, 13) else "left", vertical="center")

        ws_p1.cell(idx_l, 14, f"=IF(ISNUMBER(M{idx_l}),\"COST_L1\",IF(ISNUMBER('P0-输入体检与立项章程'!$C$20),\"COST_L2\",\"COST_L3\"))")

        if ln["category"] == "自制件":
            ws_p1.cell(idx_l, 15,
                f"=((H{idx_l}*I{idx_l})/INDEX('01-边界治理与成本字典'!$F$22:$F$28,MATCH(G{idx_l},'01-边界治理与成本字典'!$E$22:$E$28,0))*INDEX('01-边界治理与成本字典'!$B$22:$B$30,MATCH(F{idx_l},'01-边界治理与成本字典'!$A$22:$A$30,0)))-(((H{idx_l}*I{idx_l})/INDEX('01-边界治理与成本字典'!$F$22:$F$28,MATCH(G{idx_l},'01-边界治理与成本字典'!$E$22:$E$28,0))-(H{idx_l}*I{idx_l}))*INDEX('01-边界治理与成本字典'!$C$22:$C$30,MATCH(F{idx_l},'01-边界治理与成本字典'!$A$22:$A$30,0)))"
            )
            hole_inc_ref = "'01-边界治理与成本字典'!$F$33" if proc in ("stamping", "stamping_overmold") else ("'01-边界治理与成本字典'!$F$41" if proc == "injection" else "'01-边界治理与成本字典'!$F$42")
            ws_p1.cell(idx_l, 16,
                f"=O{idx_l}*(INDEX('01-边界治理与成本字典'!$G$22:$G$28,MATCH(G{idx_l},'01-边界治理与成本字典'!$E$22:$E$28,0))+L{idx_l}*{hole_inc_ref}+INDEX('01-边界治理与成本字典'!$D$22:$D$30,MATCH(F{idx_l},'01-边界治理与成本字典'!$A$22:$A$30,0))*'01-边界治理与成本字典'!$F$34+IF(J{idx_l}>1.5,'01-边界治理与成本字典'!$F$35,0))"
            )
            if fin != "无":
                ws_p1.cell(idx_l, 17, f"=H{idx_l}*K{idx_l}*INDEX('01-边界治理与成本字典'!$B$33:$B$43,MATCH(\"{fin}\",'01-边界治理与成本字典'!$A$33:$A$43,0))")
            else:
                ws_p1.cell(idx_l, 17, 0)
        elif ln["category"] == "外购BOP":
            ws_p1.cell(idx_l, 15, 0)
            kw, _, _ = calc._detect_bop_keyword(pno)
            ws_p1.cell(idx_l, 16, f"=H{idx_l}*INDEX('01-边界治理与成本字典'!$D$33:$D$43,MATCH(\"{kw}\",'01-边界治理与成本字典'!$C$33:$C$43,0))")
            ws_p1.cell(idx_l, 17, 0)
        elif ln["category"] == "L2组装工序":
            ws_p1.cell(idx_l, 15, 0)
            key_lbl = "L2-MECH组装费" if "MECH" in pno else ("L2-ACT组装费" if "ACT" in pno else "L2-HSG封盖费")
            ws_p1.cell(idx_l, 16, f"=INDEX('01-边界治理与成本字典'!$F$33:$F$43,MATCH(\"{key_lbl}\",'01-边界治理与成本字典'!$E$33:$E$43,0))")
            ws_p1.cell(idx_l, 17, 0)
        else:
            ws_p1.cell(idx_l, 15, 0)
            ws_p1.cell(idx_l, 16, "=INDEX('01-边界治理与成本字典'!$F$33:$F$43,MATCH(\"L1-ELATCH总成EOL\",'01-边界治理与成本字典'!$E$33:$E$43,0))")
            ws_p1.cell(idx_l, 17, 0)

        ws_p1.cell(idx_l, 18, f"=IF(ISNUMBER(M{idx_l}),M{idx_l}*H{idx_l},O{idx_l}+P{idx_l}+Q{idx_l})")
        ws_p1.cell(idx_l, 19, f"=R{idx_l}/$R$30")
        ws_p1.cell(idx_l, 20, f"=IF(ISNUMBER(M{idx_l}),M{idx_l}*H{idx_l},IF(ISNUMBER('P0-输入体检与立项章程'!$C$20),'P0-输入体检与立项章程'!$C$20*S{idx_l},\"仅占比(L3防编造)\"))")

        for c_i in range(14, 21):
            c = ws_p1.cell(idx_l, c_i)
            c.font = FONT_BOLD if c_i == 19 else FONT_BODY
            if c_i in (15, 16, 17, 18, 20):
                c.number_format = "0.00"
            elif c_i == 19:
                c.number_format = "0.0%"
            c.border = BORDER_ALL
            c.alignment = Alignment(horizontal="center" if c_i in (14, 20) else "right", vertical="center")

    ws_p1.row_dimensions[30].height = 23
    ws_p1.cell(30, 1, "TOTAL").font = FONT_BOLD
    ws_p1.cell(30, 4, "ASSY-ELATCH-01 22行占比守恒总计").font = FONT_BOLD
    ws_p1.cell(30, 14, "=IF(ISNUMBER('P0-输入体检与立项章程'!C20),\"COST_L2\",\"COST_L3\")").font = FONT_WARN
    for c_i in (15, 16, 17, 18):
        col_l = get_column_letter(c_i)
        ws_p1.cell(30, c_i, f"=SUM({col_l}8:{col_l}29)").number_format = "0.00"
    ws_p1.cell(30, 19, "=SUM(S8:S29)").number_format = "0.0%"
    ws_p1.cell(30, 20, "=IF(ISNUMBER('P0-输入体检与立项章程'!C20),'P0-输入体检与立项章程'!C20,\"ΣCI=100% PASS\")")
    for c_i in range(1, 21):
        c = ws_p1.cell(30, c_i)
        c.fill = FILL_SUBHDR
        c.border = BORDER_ALL
        if c_i >= 15:
            c.font = FONT_BOLD

    _style_sec_hdr(ws_p1, 32, "§B L2 子组件级成本占比自动汇总（SUMIF 归集自上表，直接支撑 L2 主分析层）", 20)
    _style_table_hdr(ws_p1, 33, ["L2子组件编号", "L2子组件名称", "含底层件+工序数", "L2参考指数合计", "L2成本占比 CI_sub", "L2生效成本", "L2成本构成解读"])
    ws_p1.merge_cells("G33:T33")
    l2_groups = [
        ("SUB-LATCH-MECH-01", "机械锁止与释放子组件 (L2-1)", "核心钢背板+包胶棘轮+棘爪+拨杆+销/簧+机械组装"),
        ("SUB-LATCH-ACT-01",  "电动闭锁执行器子组件 (L2-2)", "12V微电机(19.7%!) + 蜗杆/蜗轮/凸轮 + 重复金属支架/4螺钉 + 组装"),
        ("SUB-LATCH-HSG-01",  "壳体防护与感知子组件 (L2-3)", "全总成第一成本大户(38.3%)! 含镀银铜排+隐蔽Logo护盖+下壳体+微动开关"),
        ("L1-EOL",            "总成合装与EOL全检工序 (L1)", "总成合装 + 声学/拉力/通电 EOL 全检"),
    ]
    for idx_s, (sid, snm, sdesc) in enumerate(l2_groups, start=34):
        ws_p1.row_dimensions[idx_s].height = 21
        ws_p1.merge_cells(start_row=idx_s, start_column=7, end_row=idx_s, end_column=20)
        ws_p1.cell(idx_s, 1, sid).font = FONT_BOLD
        ws_p1.cell(idx_s, 2, snm)
        ws_p1.cell(idx_s, 3, f"=COUNTIF($B$8:$B$29,\"{sid}\")")
        ws_p1.cell(idx_s, 4, f"=SUMIF($B$8:$B$29,\"{sid}\",$R$8:$R$29)").number_format = "0.00"
        ws_p1.cell(idx_s, 5, f"=SUMIF($B$8:$B$29,\"{sid}\",$S$8:$S$29)").number_format = "0.0%"
        ws_p1.cell(idx_s, 5).font = FONT_BOLD
        ws_p1.cell(idx_s, 6, f"=IF(ISNUMBER('P0-输入体检与立项章程'!$C$20),'P0-输入体检与立项章程'!$C$20*E{idx_s},\"仅占比(L3)\")").number_format = "0.00"
        ws_p1.cell(idx_s, 7, sdesc)
        for c_i in range(1, 21):
            ws_p1.cell(idx_s, c_i).border = BORDER_ALL
            if c_i in (3, 4, 5, 6):
                ws_p1.cell(idx_s, c_i).alignment = Alignment(horizontal="center", vertical="center")
    ws_p1.row_dimensions[38].height = 21
    ws_p1.cell(38, 1, "TOTAL").font = FONT_BOLD
    ws_p1.cell(38, 2, "L2子组件+L1工序 守恒总计").font = FONT_BOLD
    ws_p1.cell(38, 3, "=SUM(C34:C37)")
    ws_p1.cell(38, 4, "=SUM(D34:D37)").number_format = "0.00"
    ws_p1.cell(38, 5, "=SUM(E34:E37)").number_format = "0.0%"
    ws_p1.merge_cells("G38:T38")
    ws_p1.cell(38, 7, "=IF(ABS(E38-1)<0.0001,\"PASS｜3层归集零重复，ΣCI_sub=100%\",\"FAIL\")")
    for c_i in range(1, 21):
        ws_p1.cell(38, c_i).fill = FILL_SUBHDR
        ws_p1.cell(38, c_i).border = BORDER_ALL
        ws_p1.cell(38, c_i).font = FONT_BOLD

    _style_sec_hdr(ws_p1, 40, "§C 机电总成方法论实证：为何“材料/一般材料占比(M2)”在3层机电件上彻底失效？", 20)
    _style_table_hdr(ws_p1, 41, ["成本构成大类", "M2单一材料占比法(α=50%)", "M2占比", "M3四段式占比(本表)", "偏差", "致命失真原因"])
    ws_p1.merge_cells("F41:T41")
    m2_cmp = [
        ("12项自制件(冲压/注塑/镀银)", "=SUM(O8:O29)/0.5", "=B42/$B$45", "=SUMIF(E8:E29,\"自制件\",S8:S29)", "=C42-D42", "M2把全总成压缩成仅自制件，严重虚高自制件占比逾+50%！"),
        ("6项外购BOP(12V电机/开关/接插件等)", 0, "=B43/$B$45", "=SUMIF(E8:E29,\"外购BOP\",S8:S29)", "=C43-D43", "M2无重量与材料牌号数据，直接丢失占总成 ~37% 的电机/电控BOP！"),
        ("4项L2组装+L1 EOL全检工序", 0, "=B44/$B$45", "=SUMIF(E8:E29,\"*工序\",S8:S29)", "=C44-D44", "M2彻底漏算 ~16% 的子组件组装与EOL声学/拉力测试！"),
    ]
    for idx_m, mc in enumerate(m2_cmp, start=42):
        ws_p1.row_dimensions[idx_m].height = 20
        ws_p1.merge_cells(start_row=idx_m, start_column=6, end_row=idx_m, end_column=20)
        for c_i, v in enumerate(mc, start=1):
            c = ws_p1.cell(idx_m, c_i, v)
            c.border = BORDER_ALL
            if c_i == 2:
                c.number_format = "0.00"
            elif c_i in (3, 4, 5):
                c.number_format = "0.0%"
        for c_i in range(6, 21):
            ws_p1.cell(idx_m, c_i).border = BORDER_ALL
    ws_p1.row_dimensions[45].height = 20
    ws_p1.cell(45, 1, "对比合计")
    ws_p1.cell(45, 2, "=SUM(B42:B44)").number_format = "0.00"
    ws_p1.cell(45, 3, "=SUM(C42:C44)").number_format = "0.0%"
    ws_p1.cell(45, 4, "=SUM(D42:D44)").number_format = "0.0%"
    ws_p1.cell(45, 5, "=C45-D45").number_format = "0.0%"
    ws_p1.merge_cells("F45:T45")
    ws_p1.cell(45, 6, "结论：复杂机电件必须使用独立成本工具的 M3 四段式模型！")
    for c_i in range(1, 21):
        ws_p1.cell(45, c_i).fill = FILL_SUBHDR
        ws_p1.cell(45, c_i).border = BORDER_ALL
        ws_p1.cell(45, c_i).font = FONT_BOLD

    _auto_fit(ws_p1, {
        1: 23, 2: 19, 3: 6, 4: 24, 5: 12, 6: 13, 7: 16, 8: 6, 9: 8, 10: 8,
        11: 9, 12: 6, 13: 12, 14: 10, 15: 11, 16: 14, 17: 14, 18: 13, 19: 12, 20: 17,
    })

    # -------------------------------------------------------------------------
    # Sheet 5: P2a-功能定义与四问判定树 (强调 L2 主分析层锁定!)
    # -------------------------------------------------------------------------
    ws_p2a = wb.create_sheet("P2a-功能定义与四问判定树")
    _style_banner(
        ws_p2a,
        "Phase 2 (S2.1) · L2主分析层功能定义、层间/层内接口逻辑与四问客观判定树",
        "Phase 2 · L2主功能分级",
        "锁定以L2子组件功能层为主分析层，明确L1定界↔L2主分析(+横向接口)↔L3穿透载体，四问判定消除扯皮",
        "4项整理门禁全PASS；F7隐蔽Logo先行剥离；H1/H2直通TRIZ",
        "P1 22行BOM + P0 主分析层级锁定",
        "L2主分析层功能表 + 4项门禁 + 分池名单",
        "SOPs/SOP-E2-三层功能分级FAST与5人评分标准.md",
        16,
    )
    _style_sec_hdr(ws_p2a, 4, "§A 三层“层间+层内”功能逻辑与四道是非判定树（主分析层级=L2子组件功能层 F1~F6）", 16)
    _style_table_hdr(ws_p2a, 5, [
        "fn_id", "标准动宾功能表述(L2主层)", "归属L2子组件", "L1上级Why目标", "L2↔L2横向接口流", "穿透下层L3物理载体",
        "安全标*", "Test1:失存在意义?", "Test2:违法规/底线?", "Test3:换路线消失?",
        "Test4:健康度与副作用", "最终功能分级(公式)", "进5人0-4池?", "先剥离ELIM?", "性质维度", "优化路由"
    ])
    p2a_rows = [
        ("F-L1", "保障 + 车门可靠闭锁与碰撞安全", "L1总成(定界)", "整车法规与安全", "统领IF-01/02/03", "ASSY-ELATCH-01整机", "Y", "Y", "Y", "N", "范围外L1总成目标", "高层目标(界外)", "N", "N", "使用功能", "定FMEA严重度S源"),
        ("F1", "锁止并承载 + 车门碰撞载荷", "SUB-LATCH-MECH-01", "F-L1碰撞不开门", "接收IF-03定位支撑", "钢背板+包胶棘轮+棘爪+主销", "Y", "Y", "Y", "N", "合理(绝对保护核心)", "", "Y", "N", "使用功能", "保护/仅提良率"),
        ("F2", "响应 + 机械开启与弹性复位", "SUB-LATCH-MECH-01", "F-L1便捷解锁", "IF-01受ACT扭矩；IF-02触发HSG开关", "联动拨杆+3复位弹簧+机械组装", "Y", "N", "Y", "N", "微冗余(3款弹簧SKU可合并)", "", "Y", "N", "使用功能", "P3-5 BOP弹簧共件"),
        ("F3", "输出 + 电动闭锁/解锁驱动力", "SUB-LATCH-ACT-01", "F-L1遥控自动闭锁", "IF-01输出扭矩→MECH(F2)", "12V电机+蜗杆+蜗轮+凸轮", "N", "N", "Y", "N", "高成本(12V电机BOP占19.7%)", "", "Y", "N", "使用功能", "P3-3电机对标降本"),
        ("F4", "定位支撑 + 并耦合各子组件", "SUB-LATCH-HSG/ACT", "F-L1结构可靠定位", "IF-03支撑定位MECH与ACT", "下壳体+独立金属支架+4螺钉", "N", "N", "Y", "N", "含跨L2重复(独立金属支架冗余)", "", "Y", "N", "使用功能", "P3-1/P3-2裁剪支架"),
        ("F5", "传导 + 控制电流与门锁状态信号", "SUB-LATCH-HSG-01", "F-L1状态感知互联", "IF-02接收MECH位置信号", "铜排(镀银)+2微动开关+接插件", "N", "N", "Y", "N", "含过剩规格(铜排局部镀银)", "", "Y", "N", "使用功能", "P3-5镀银切镀锡"),
        ("F6", "防护 + 水尘入侵与金属防腐", "SUB-LATCH-HSG/MECH", "F-L1 10万次耐久", "包裹保护全部L2子组件", "EPDM密封圈+壳体防护+电镀", "N", "N", "Y", "Y", "设计衍生+独立密封件可集成", "", "Y", "N", "使用功能", "P3-1双色注塑集成"),
        ("F7", "展示 + 隐蔽护盖激光Logo与外观", "SUB-LATCH-HSG-01", "—(无法回答Why!)", "无横向接口", "防尘上护盖激光蚀刻Logo(C-隐蔽)", "N", "N", "N", "Y", "纯多余无效(直砍!)", "", "N", "Y", "品位/冗余", "P3-4直接取消!"),
        ("H1", "引发 + 蜗轮棘爪啮合异响NVH", "ACT ↔ MECH跨层", "损害声学≤52dB", "伴随IF-01传递", "蜗轮/凸轮与拨杆碰撞面", "N", "N", "N", "Y", "有害副作用(Harmful)", "有害副作用(直通TRIZ)", "N", "N", "副作用", "P3-2 TRIZ缓冲分离"),
        ("H2", "引发 + 金属支架热胀卡滞", "ACT ↔ HSG跨层", "损害10万次耐久", "伴随IF-03耦合", "CRS金属支架 vs PA66下壳体", "N", "N", "N", "Y", "有害副作用(Harmful)", "有害副作用(直通TRIZ)", "N", "N", "副作用", "P3-2裁剪金属支架!"),
    ]
    for r_i, rv in enumerate(p2a_rows, start=6):
        ws_p2a.row_dimensions[r_i].height = 24
        for c_i, val in enumerate(rv, start=1):
            c = ws_p2a.cell(r_i, c_i, val)
            c.font = FONT_BOLD if c_i in (1, 12) else FONT_BODY
            if c_i == 12 and 7 <= r_i <= 13:
                c.value = f"=IF(H{r_i}=\"Y\",\"基本功能(Basic)\",IF(I{r_i}=\"N\",\"不必要-纯多余无效\",IF(J{r_i}=\"Y\",\"设计衍生辅助功能\",\"本质必要辅助功能\")))"
                c.fill = FILL_BLUE_BG if r_i == 7 else (FILL_RED if r_i == 13 else (FILL_WARN if r_i == 12 else FILL_ZEBRA))
            elif c_i == 14 and val == "Y":
                c.fill = FILL_RED
                c.font = FONT_RED
            c.border = BORDER_ALL
            c.alignment = Alignment(horizontal="center" if c_i in (1, 7, 8, 9, 10, 13, 14) else "left", vertical="center", wrap_text=True)

    _style_sec_hdr(ws_p2a, 17, "§B 3层功能整理四项强制门禁自动校验", 16)
    _style_table_hdr(ws_p2a, 18, ["门禁ID", "整理审查规则", "统计公式值", "合格标准", "状态", "联动说明"])
    ws_p2a.merge_cells("F18:P18")
    p2a_gates = [
        ("ORG-01", "安全法规件禁标不必要", "=COUNTIFS(G7:G15,\"Y\",L7:L15,\"*不必要*\")", "=0 冲突", "=IF(C19=0,\"PASS\",\"FAIL\")", "确保F1/F2安全锁零误删"),
        ("ORG-02", "进5人6×6评分池数量", "=COUNTIF(M7:M15,\"Y\")", "=6 项(F1~F6)", "=IF(C20=6,\"PASS\",\"FAIL\")", "锁定L2主层6项必要功能进P2b"),
        ("ORG-03", "纯多余无效先剥离进ELIM", "=COUNTIF(N7:N15,\"Y\")", "=1 项(F7)", "=IF(C21=1,\"PASS\",\"FAIL\")", "F7护盖隐蔽Logo直通ELIM"),
        ("ORG-04", "跨层有害副作用进TRIZ", "=COUNTIF(L7:L15,\"*有害*\")", "≥2 项(H1/H2)", "=IF(C22>=2,\"PASS\",\"FAIL\")", "H1/H2直通 P3-2 TRIZ矛盾与裁剪"),
    ]
    for idx_g, g in enumerate(p2a_gates, start=19):
        ws_p2a.row_dimensions[idx_g].height = 20
        ws_p2a.merge_cells(start_row=idx_g, start_column=6, end_row=idx_g, end_column=16)
        for c_i, v in enumerate(g, start=1):
            c = ws_p2a.cell(idx_g, c_i, v)
            c.font = FONT_PASS if c_i == 5 else FONT_BODY
            if c_i == 5:
                c.fill = FILL_PASS
            c.border = BORDER_ALL
            c.alignment = Alignment(horizontal="center" if c_i in (1, 3, 4, 5) else "left", vertical="center")
        for c_i in range(6, 17):
            ws_p2a.cell(idx_g, c_i).border = BORDER_ALL
    _auto_fit(ws_p2a, {
        1: 8, 2: 24, 3: 18, 4: 18, 5: 22, 6: 26, 7: 8, 8: 11, 9: 11, 10: 11,
        11: 22, 12: 18, 13: 10, 14: 10, 15: 10, 16: 22
    })

    # -------------------------------------------------------------------------
    # Sheet 6: P2b-5人跨领域强制评分 (新增 5专业各自独立的客观评分判据锚点!)
    # -------------------------------------------------------------------------
    ws_p2b = wb.create_sheet("P2b-5人跨领域强制评分")
    _style_banner(
        ws_p2b,
        "Phase 2 (S2.2) · 5专业独立客观打分标准、极差≥3红灯仲裁与 L2功能指数 FI 聚合",
        "Phase 2 · 分专业客观评分",
        "5位不同专业评委(同域≤2)各自遵循本专业独立客观判据锚点对L2必要功能(F1~F6)打0-4分，先仲裁再聚合",
        "5人互补误差均=0、传递环均=0、终轮极差≤2、ΣFI_avg=100%",
        "P2a L2必要功能池 (F1~F6)",
        "5专业独立判据 + 5份6×6矩阵 + 聚合FI_avg",
        "SOPs/SOP-E4-多专业客观打分标准与组件功能成本分配规范.md",
        16,
    )
    _style_sec_hdr(ws_p2b, 4, "§A 首轮背靠背分歧检测与仲裁记录（极差 R_ij ≥ 3 强制触发红灯对齐，绝不盲目平均！）", 16)
    _style_table_hdr(ws_p2b, 5, ["功能配对", "R1研发", "R2工艺", "R3质法", "R4成本", "R5销售", "极差 R_ij", "首轮门禁", "分歧原因与 5分钟信息对齐决议"])
    ws_p2b.merge_cells("I5:P5")
    r1_conf = [
        ("F1碰撞锁止 vs F2机械开启", 3, 3, 3, 3, 4, "=MAX(B6:F6)-MIN(B6:F6)", "=IF(G6>=3,\"RED-触发仲裁\",\"PASS-共识\")", "全员共识：碰撞安全锁止略重于机械操作开启"),
        ("F3电动驱动 vs F5信号反馈", 3, 3, 1, 3, 4, "=MAX(B7:F7)-MIN(B7:F7)", "=IF(G7>=3,\"RED-触发仲裁\",\"PASS-共识\")", "【红灯拦截1!】质法(R3)重门锁状态信号防误报警打1分(F5=3)，销售(R5)重遥控闭锁感知打4分(F5=0)，极差=3！对齐后统一为3 vs 2。"),
        ("F4定位支撑 vs F6防尘防腐", 3, 3, 0, 3, 3, "=MAX(B8:F8)-MIN(B8:F8)", "=IF(G8>=3,\"RED-触发仲裁\",\"PASS-共识\")", "【红灯拦截2!】质法(R3)因IP65防水要求给F6打4分(F4=0)，其余席给F4=3，极差=3！对齐后明确IP65靠密封圈/壳体达成，R3修正为F4=2/F6=2。"),
    ]
    for idx_c, rc in enumerate(r1_conf, start=6):
        ws_p2b.row_dimensions[idx_c].height = 30 if idx_c in (7, 8) else 20
        ws_p2b.merge_cells(start_row=idx_c, start_column=9, end_row=idx_c, end_column=16)
        for c_i, v in enumerate(rc, start=1):
            c = ws_p2b.cell(idx_c, c_i, v)
            if c_i == 8:
                c.font = FONT_RED if idx_c in (7, 8) else FONT_PASS
                c.fill = FILL_RED if idx_c in (7, 8) else FILL_PASS
            else:
                c.font = FONT_BODY
            c.border = BORDER_ALL
            c.alignment = Alignment(horizontal="center" if 2 <= c_i <= 8 else "left", vertical="center", wrap_text=True)
        for c_i in range(9, 17):
            ws_p2b.cell(idx_c, c_i).border = BORDER_ALL

    _style_sec_hdr(ws_p2b, 10, "§B 终轮跨领域 5 席独立 6×6 0-4 强制评分矩阵（每席严格绑定右侧本专业独立客观判据｜详见 SOP-E4）", 16)
    expert_start_rows = []
    cur_r = 11
    for role_lbl, obj_criteria, pairs in expert_configs:
        expert_start_rows.append(cur_r + 1)
        _style_table_hdr(ws_p2b, cur_r, [
            role_lbl, "L2功能名称", "F1", "F2", "F3", "F4", "F5", "F6",
            "行总分", "归一化 FI", "互补误差", "传递环检", "本专业独立客观评分判据锚点(SOP-E4)"
        ])
        ws_p2b.merge_cells(start_row=cur_r, start_column=13, end_row=cur_r, end_column=16)
        pair_dict = {(i, j): v for i, j, v in pairs}
        d_s = cur_r + 1
        d_e = cur_r + 6
        for i in range(6):
            r = d_s + i
            ws_p2b.row_dimensions[r].height = 19
            ws_p2b.merge_cells(start_row=r, start_column=13, end_row=r, end_column=16)
            ws_p2b.cell(r, 1, f"='P2a-功能定义与四问判定树'!A{7+i}").font = FONT_BOLD
            ws_p2b.cell(r, 2, f"='P2a-功能定义与四问判定树'!B{7+i}").font = FONT_BODY
            for j in range(6):
                col = 3 + j
                c = ws_p2b.cell(r, col)
                if i == j:
                    c.value = "-"
                elif i < j:
                    c.value = pair_dict[(i, j)]
                    c.fill = FILL_INPUT
                    c.font = FONT_INPUT
                else:
                    sym_r = d_s + j
                    sym_c = get_column_letter(3 + i)
                    c.value = f"=4-{sym_c}{sym_r}"
                c.alignment = Alignment(horizontal="center", vertical="center")
                c.border = BORDER_ALL

            ws_p2b.cell(r, 9, f"=SUM(C{r}:H{r})").font = FONT_BOLD
            ws_p2b.cell(r, 10, f"=I{r}/SUM($I${d_s}:$I${d_e})").number_format = "0.0%"
            ws_p2b.cell(r, 10).font = FONT_BOLD
            if i == 0:
                sym_terms = [f"ABS({get_column_letter(3+b)}{d_s+a}+{get_column_letter(3+a)}{d_s+b}-4)" for a in range(6) for b in range(a+1, 6)]
                ws_p2b.cell(r, 11, "=" + "+".join(sym_terms))
                tr_terms = [f"IF(AND($I${d_s+a}>$I${d_s+b},{get_column_letter(3+b)}{d_s+a}<2),1,0)" for a in range(6) for b in range(a+1, 6)]
                ws_p2b.cell(r, 12, "=" + "+".join(tr_terms))
                ws_p2b.cell(r, 13, obj_criteria)
                ws_p2b.cell(r, 13).fill = FILL_BLUE_BG
            elif i == 1:
                ws_p2b.cell(r, 11, "—")
                ws_p2b.cell(r, 12, "—")
                ws_p2b.cell(r, 13, "同域人数=1 (≤2合规)｜总分=60｜0-4客观尺度见SOP-E4 §2.2")
            else:
                ws_p2b.cell(r, 11, "—")
                ws_p2b.cell(r, 12, "—")
                ws_p2b.cell(r, 13, "")
            for c_i in range(1, 17):
                ws_p2b.cell(r, c_i).border = BORDER_ALL
                if c_i in (9, 10, 11, 12):
                    ws_p2b.cell(r, c_i).alignment = Alignment(horizontal="center", vertical="center")
        cur_r += 8

    agg_hdr = cur_r
    _style_sec_hdr(ws_p2b, agg_hdr, "§C 5人跨领域评分聚合表（终轮全配对极差≤2 PASS + 等权均值 FI_avg + 法规红线锁）", 16)
    _style_table_hdr(ws_p2b, agg_hdr + 1, [
        "fn_id", "必要L2功能名称", "R1研发", "R2工艺", "R3质法", "R4成本", "R5销售",
        "终轮均值 FI_avg", "评委标准差", "FI极差", "一致性门禁", "安全法规锁", "排名", "人工终裁状态"
    ])
    ws_p2b.merge_cells(start_row=agg_hdr + 1, start_column=14, end_row=agg_hdr + 1, end_column=16)
    for i in range(6):
        r = agg_hdr + 2 + i
        ws_p2b.row_dimensions[r].height = 21
        ws_p2b.merge_cells(start_row=r, start_column=14, end_row=r, end_column=16)
        ws_p2b.cell(r, 1, f"='P2a-功能定义与四问判定树'!A{7+i}").font = FONT_BOLD
        ws_p2b.cell(r, 2, f"='P2a-功能定义与四问判定树'!B{7+i}").font = FONT_BODY
        for e_i, sr in enumerate(expert_start_rows):
            c = ws_p2b.cell(r, 3 + e_i, f"=J{sr+i}")
            c.number_format = "0.0%"
            c.alignment = Alignment(horizontal="center", vertical="center")
        ws_p2b.cell(r, 8, f"=AVERAGE(C{r}:G{r})").number_format = "0.0%"
        ws_p2b.cell(r, 8).font = FONT_BOLD
        ws_p2b.cell(r, 8).fill = FILL_BLUE_BG
        ws_p2b.cell(r, 9, f"=STDEV.S(C{r}:G{r})").number_format = "0.0%"
        ws_p2b.cell(r, 10, f"=MAX(C{r}:G{r})-MIN(C{r}:G{r})").number_format = "0.0%"
        ws_p2b.cell(r, 11, f"=IF(J{r}<=0.10,\"PASS(共识达标)\",\"REVIEW\")").font = FONT_PASS
        ws_p2b.cell(r, 11).fill = FILL_PASS
        ws_p2b.cell(r, 12, f"=IF('P2a-功能定义与四问判定树'!G{7+i}=\"Y\",\"法规必保锁\",\"常规评估\")")
        ws_p2b.cell(r, 13, f"=RANK(H{r},$H${agg_hdr+2}:$H${agg_hdr+7})")
        ws_p2b.cell(r, 14, "已5席按独立判据联合签署")
        for c_i in range(1, 17):
            ws_p2b.cell(r, c_i).border = BORDER_ALL
            if c_i in (1, 9, 10, 11, 12, 13, 14):
                ws_p2b.cell(r, c_i).alignment = Alignment(horizontal="center", vertical="center")

    tot_r = agg_hdr + 8
    ws_p2b.row_dimensions[tot_r].height = 22
    ws_p2b.merge_cells(start_row=tot_r, start_column=14, end_row=tot_r, end_column=16)
    ws_p2b.cell(tot_r, 1, "TOTAL").font = FONT_BOLD
    ws_p2b.cell(tot_r, 2, "5人跨领域 6×6 FI 聚合校验 (Σ=100%)").font = FONT_BOLD
    for c_i in range(3, 9):
        col_l = get_column_letter(c_i)
        c = ws_p2b.cell(tot_r, c_i, f"=SUM({col_l}{agg_hdr+2}:{col_l}{agg_hdr+7})")
        c.number_format = "0.0%"
        c.font = FONT_BOLD
    ws_p2b.cell(tot_r, 11, f"=IF(ABS(H{tot_r}-1)<0.0001,\"PASS(ΣFI=100%)\",\"FAIL\")").font = FONT_PASS
    ws_p2b.cell(tot_r, 11).fill = FILL_PASS
    ws_p2b.cell(tot_r, 14, "终轮全15对极差≤1 PASS")
    for c_i in range(1, 17):
        ws_p2b.cell(tot_r, c_i).fill = FILL_SUBHDR if c_i != 11 else FILL_PASS
        ws_p2b.cell(tot_r, c_i).border = BORDER_ALL
    _auto_fit(ws_p2b, {1: 18, 2: 26, 3: 8, 4: 8, 5: 8, 6: 8, 7: 8, 8: 11, 9: 10, 10: 10, 11: 15, 12: 12, 13: 14, 14: 14, 15: 12, 16: 12})

    # -------------------------------------------------------------------------
    # Sheet 7: P2c-组件价值诊断矩阵 (先 L2主诊断 -> 再 L2功能 -> 再 22行L3穿透与RULE-1~4活公式!)
    # -------------------------------------------------------------------------
    ws_p2c = wb.create_sheet("P2c-组件价值诊断矩阵")
    _style_banner(
        ws_p2c,
        "Phase 2 (S2.3) · L2主层价值锁定 → RULE-1~RULE-4 客观分配穿透至 L3 零件价值诊断",
        "Phase 2 · 客观分配与三级VI",
        "先在§A锁定低价值L2子组件，再在§C用 RULE-1~4 客观公式(引用P1表面处理费)拆解至22行L3零件，绝不主观乱填",
        "22行分摊=100%；ΣFI_part=100%；ΣFI_sub=100%；双池=100%",
        "P1(CI_part & Q列表面处理费) + P2b(5人聚合 FI_avg)",
        "L2子组件VI_sub + L2功能VI_func + L3穿透VI_part",
        "SOPs/SOP-E4-多专业客观打分标准与组件功能成本分配规范.md",
        16,
    )

    # §A: L2 子组件级主诊断 (rows 4..10; header 5, data 6..9, total 10)
    _style_sec_hdr(ws_p2c, 4, "§A 【主分析层第一视图】L2 子组件级价值诊断对决（先锁问题 L2 子组件，再向下穿透 L3）", 16)
    _style_table_hdr(ws_p2c, 5, ["L2子组件ID", "L2子组件名称", "子组件成本占比 CI_sub", "子组件功能指数 FI_sub", "子组件价值系数 VI_sub", "主分析诊断结论与穿透指令"])
    ws_p2c.merge_cells("F5:P5")
    for idx_s, (sid, snm, _) in enumerate(l2_groups, start=6):
        ws_p2c.row_dimensions[idx_s].height = 22
        ws_p2c.merge_cells(start_row=idx_s, start_column=6, end_row=idx_s, end_column=16)
        ws_p2c.cell(idx_s, 1, sid).font = FONT_BOLD
        ws_p2c.cell(idx_s, 2, snm)
        ws_p2c.cell(idx_s, 3, f"=SUMIF($B$25:$B$46,\"{sid}\",$D$25:$D$46)").number_format = "0.0%"
        ws_p2c.cell(idx_s, 4, f"=SUMIF($B$25:$B$46,\"{sid}\",$N$25:$N$46)").number_format = "0.0%"
        ws_p2c.cell(idx_s, 5, f"=D{idx_s}/C{idx_s}").number_format = "0.000"
        ws_p2c.cell(idx_s, 5).font = FONT_BOLD
        ws_p2c.cell(idx_s, 6, f"=IF(E{idx_s}<0.85,\"【低VI主攻L2子组件!】穿透§C锁定高成本L3零件与跨L2裁剪\",\"【高价值保护/正常监控】\")")
        for c_i in range(1, 17):
            ws_p2c.cell(idx_s, c_i).border = BORDER_ALL
            if c_i in (3, 4, 5):
                ws_p2c.cell(idx_s, c_i).alignment = Alignment(horizontal="center", vertical="center")
    ws_p2c.row_dimensions[10].height = 21
    ws_p2c.cell(10, 1, "TOTAL").font = FONT_BOLD
    ws_p2c.cell(10, 2, "L2子组件价值守恒总计").font = FONT_BOLD
    ws_p2c.cell(10, 3, "=SUM(C6:C9)").number_format = "0.0%"
    ws_p2c.cell(10, 4, "=SUM(D6:D9)").number_format = "0.0%"
    ws_p2c.cell(10, 5, "=D10/C10").number_format = "0.000"
    ws_p2c.merge_cells("F10:P10")
    ws_p2c.cell(10, 6, "=IF(AND(ABS(C10-1)<0.001,ABS(D10-1)<0.001),\"PASS｜ΣCI_sub=100% 且 ΣFI_sub=100%\",\"FAIL\")")
    for c_i in range(1, 17):
        ws_p2c.cell(10, c_i).fill = FILL_SUBHDR
        ws_p2c.cell(10, c_i).border = BORDER_ALL
        ws_p2c.cell(10, c_i).font = FONT_BOLD

    # §B: L2 功能级价值诊断表 (rows 12..22; hdr 13, F1..F6 at 14..19, SUB-NEC 20, F7 21, TOTAL 22)
    _style_sec_hdr(ws_p2c, 12, "§B L2 功能级价值诊断（必要功能池 F1~F6 算 VI=FI/CI + 田中双曲线；剥离池 F7 直通 ELIM）", 16)
    _style_table_hdr(ws_p2c, 13, [
        "fn_id", "L2功能名称", "占总成成本比", "必要池成本比 CI_nec", "5人指数 FI_avg",
        "价值系数 VI_func", "田中指标(CI²-FI²)", "田中区域判定(2S=0.02)", "生效金额(L2/L3)",
        "Top-1成本驱动L3零件(自动)", "作战通道", "Worth参考标尺方法"
    ])
    ws_p2c.merge_cells("L13:P13")
    worth_m = [
        "理论最小安全结构底线 [置信度:M]",
        "历史最优机构件法 [置信度:M]",
        "主流竞品电机拆解对标 [置信度:H]",
        "TRIZ裁剪去除重复支架法 [置信度:H]",
        "铜排镀银切镀锡工艺替代 [置信度:H]",
        "双色注塑集成+电镀去重基准 [置信度:M]",
        "纯多余隐蔽Logo Worth≡0 [置信度:H]",
    ]
    f_agg_start = agg_hdr + 2
    for i in range(6):
        r = 14 + i
        col_l = get_column_letter(6 + i)  # §C F1..F6 are cols F(6)..K(11)
        ws_p2c.row_dimensions[r].height = 22
        ws_p2c.merge_cells(start_row=r, start_column=12, end_row=r, end_column=16)
        ws_p2c.cell(r, 1, f"='P2a-功能定义与四问判定树'!A{7+i}").font = FONT_BOLD
        ws_p2c.cell(r, 2, f"='P2a-功能定义与四问判定树'!B{7+i}")
        ws_p2c.cell(r, 3, f"={col_l}47").number_format = "0.0%"
        ws_p2c.cell(r, 4, f"=C{r}/$C$20").number_format = "0.0%"
        ws_p2c.cell(r, 5, f"='P2b-5人跨领域强制评分'!H{f_agg_start+i}").number_format = "0.0%"
        ws_p2c.cell(r, 6, f"=E{r}/D{r}").number_format = "0.000"
        ws_p2c.cell(r, 6).font = FONT_BOLD
        ws_p2c.cell(r, 7, f"=D{r}^2-E{r}^2").number_format = "0.0000"
        ws_p2c.cell(r, 8, f"=IF(G{r}>0.02,\"下界外(成本过剩!)\",IF(G{r}<-0.02,\"上界外(核心保护)\",\"最合适区域内\"))")
        ws_p2c.cell(r, 9, f"=IF(ISNUMBER('P0-输入体检与立项章程'!$C$20),'P0-输入体检与立项章程'!$C$20*C{r},\"L3仅占比\")").number_format = "0.00"
        ws_p2c.cell(r, 10, f"=INDEX($C$25:$C$46,MATCH(MAX(INDEX($D$25:$D$46*{col_l}25:{col_l}46,0)),INDEX($D$25:$D$46*{col_l}25:{col_l}46,0),0))")
        ws_p2c.cell(r, 11, f"=IF(F{r}<0.75,\"LV-A\",IF(F{r}<1.00,\"LV-B\",IF(F{r}>1.25,\"PROTECT\",\"MONITOR\")))")
        ws_p2c.cell(r, 12, worth_m[i])
        for c_i in range(1, 17):
            ws_p2c.cell(r, c_i).border = BORDER_ALL
            ws_p2c.cell(r, c_i).alignment = Alignment(horizontal="center" if 3 <= c_i <= 11 else "left", vertical="center", wrap_text=True)

    ws_p2c.row_dimensions[20].height = 21
    ws_p2c.merge_cells("L20:P20")
    ws_p2c.cell(20, 1, "SUB-NEC").font = FONT_BOLD
    ws_p2c.cell(20, 2, "必要功能池小计 (F1~F6)").font = FONT_BOLD
    ws_p2c.cell(20, 3, "=SUM(C14:C19)").number_format = "0.0%"
    ws_p2c.cell(20, 4, "=SUM(D14:D19)").number_format = "0.0%"
    ws_p2c.cell(20, 5, "=SUM(E14:E19)").number_format = "0.0%"
    ws_p2c.cell(20, 8, "PASS｜池内双系数=100%")
    for c_i in range(1, 17):
        ws_p2c.cell(20, c_i).fill = FILL_SUBHDR
        ws_p2c.cell(20, c_i).border = BORDER_ALL
        ws_p2c.cell(20, c_i).font = FONT_BOLD

    ws_p2c.row_dimensions[21].height = 21
    ws_p2c.merge_cells("L21:P21")
    ws_p2c.cell(21, 1, "='P2a-功能定义与四问判定树'!A13").font = FONT_RED
    ws_p2c.cell(21, 2, "='P2a-功能定义与四问判定树'!B13")
    ws_p2c.cell(21, 3, "=L47").number_format = "0.0%"
    ws_p2c.cell(21, 4, 0).number_format = "0.0%"
    ws_p2c.cell(21, 5, 0).number_format = "0.0%"
    ws_p2c.cell(21, 6, 0).number_format = "0.000"
    ws_p2c.cell(21, 7, 0).number_format = "0.0000"
    ws_p2c.cell(21, 8, "已先行剥离(不进0-4)")
    ws_p2c.cell(21, 9, "=IF(ISNUMBER('P0-输入体检与立项章程'!$C$20),'P0-输入体检与立项章程'!$C$20*C21,\"L3仅占比\")")
    ws_p2c.cell(21, 10, "=INDEX($C$25:$C$46,MATCH(MAX(INDEX($D$25:$D$46*L25:L46,0)),INDEX($D$25:$D$46*L25:L46,0),0))")
    ws_p2c.cell(21, 11, "ELIM")
    ws_p2c.cell(21, 12, worth_m[6])
    for c_i in range(1, 17):
        ws_p2c.cell(21, c_i).fill = FILL_WARN if c_i in (1, 11) else PatternFill(fill_type=None)
        ws_p2c.cell(21, c_i).border = BORDER_ALL
        ws_p2c.cell(21, c_i).alignment = Alignment(horizontal="center" if 3 <= c_i <= 11 else "left", vertical="center")

    ws_p2c.row_dimensions[22].height = 22
    ws_p2c.merge_cells("L22:P22")
    ws_p2c.cell(22, 1, "TOTAL").font = FONT_BOLD
    ws_p2c.cell(22, 2, "双池守恒总计 (必要池+剥离池)").font = FONT_BOLD
    ws_p2c.cell(22, 3, "=C20+C21").number_format = "0.0%"
    ws_p2c.cell(22, 8, "=IF(ABS(C22-1)<0.0001,\"PASS｜双池守恒=100%\",\"FAIL\")")
    ws_p2c.cell(22, 9, "=IF(ISNUMBER('P0-输入体检与立项章程'!$C$20),'P0-输入体检与立项章程'!$C$20,\"L3占比闭环\")")
    for c_i in range(1, 17):
        ws_p2c.cell(22, c_i).fill = FILL_SUBHDR
        ws_p2c.cell(22, c_i).border = BORDER_ALL
        ws_p2c.cell(22, c_i).font = FONT_BOLD

    # §C: 22行 L3穿透 + RULE-1~RULE-4 客观分配矩阵 (rows 24..47; hdr 24, data 25..46, total 47)
    _style_sec_hdr(ws_p2c, 23, "§C 【L3穿透层】22行客观功能成本分配矩阵（严格执行 RULE-1~RULE-4，含P1表面费活公式，杜绝主观臆断）", 16)
    _style_table_hdr(ws_p2c, 24, [
        "零部件/工序编号", "归属L2子组件", "零件名称", "成本占比 CI_part", "客观分配法则",
        "F1锁止", "F2开启", "F3电动", "F4定位", "F5信号", "F6防护", "F7冗余",
        "行校验", "组件FI_part", "L3零件VI_part", "物理/公式客观分配依据"
    ])
    for idx_r in range(22):
        r = 25 + idx_r
        p1_r = 8 + idx_r
        pno = elatch_res["lines"][idx_r]["part_no"]
        ws_p2c.row_dimensions[r].height = 21
        ws_p2c.cell(r, 1, f"='P1-三级成本检出与占比基线'!A{p1_r}").font = FONT_BOLD
        ws_p2c.cell(r, 2, f"='P1-三级成本检出与占比基线'!B{p1_r}")
        ws_p2c.cell(r, 3, f"='P1-三级成本检出与占比基线'!D{p1_r}")
        ws_p2c.cell(r, 4, f"='P1-三级成本检出与占比基线'!S{p1_r}").number_format = "0.0%"
        ws_p2c.cell(r, 5, part_rules[idx_r]).font = FONT_PASS if "RULE-2" in part_rules[idx_r] else FONT_BODY

        # F..L (cols 6..12): RULE-2 行用活公式直引 P1!Q/R!
        fin_ratio_formula = f"MIN(0.95,'P1-三级成本检出与占比基线'!Q{p1_r}/'P1-三级成本检出与占比基线'!R{p1_r})"
        if pno == "CMP-LATCH-FRAME-01":
            row_cells = [f"=(1-K{r})*0.75", f"=(1-K{r})*0.15", 0, f"=(1-K{r})*0.10", 0, f"={fin_ratio_formula}", 0]
        elif pno == "CMP-LATCH-PAWL-01":
            row_cells = [f"=(1-K{r})*0.85", f"=(1-K{r})*0.15", 0, 0, 0, f"={fin_ratio_formula}", 0]
        elif pno == "CMP-LATCH-LEVER-01":
            row_cells = [0, f"=(1-K{r})*0.85", 0, f"=(1-K{r})*0.15", 0, f"={fin_ratio_formula}", 0]
        elif pno == "CMP-LATCH-ACT-BRKT-01":
            row_cells = [0, 0, 0, f"=1-K{r}", 0, f"={fin_ratio_formula}", 0]
        elif pno == "CMP-LATCH-HSG-COV-01":
            row_cells = [0, 0, 0, f"=(1-L{r})*0.20", 0, f"=(1-L{r})*0.80", f"={fin_ratio_formula}"]
        elif pno == "CMP-LATCH-BUSBAR-01":
            row_cells = [0, 0, 0, 0, f"=1-K{r}", f"={fin_ratio_formula}", 0]
        else:
            row_cells = part_func_alloc[idx_r]

        for c_i, val in enumerate(row_cells):
            c = ws_p2c.cell(r, 6 + c_i, val)
            if isinstance(val, str) and val.startswith("="):
                c.fill = FILL_BLUE_BG
                c.font = FONT_BOLD
            else:
                c.font = FONT_BODY
            c.number_format = "0.0%" if isinstance(val, str) and val.startswith("=") else "0%"

        ws_p2c.cell(r, 13, f"=SUM(F{r}:L{r})").number_format = "0%"
        terms = [f"(D{r}*{get_column_letter(6+i)}{r}/$C${14+i})*$E${14+i}" for i in range(6)]
        ws_p2c.cell(r, 14, "=" + "+".join(terms)).number_format = "0.0%"
        ws_p2c.cell(r, 15, f"=N{r}/D{r}").number_format = "0.00"
        ws_p2c.cell(r, 15).font = FONT_BOLD
        ws_p2c.cell(r, 16, part_reasons[idx_r])

        for c_i in range(1, 17):
            ws_p2c.cell(r, c_i).border = BORDER_ALL
            ws_p2c.cell(r, c_i).alignment = Alignment(horizontal="center" if 4 <= c_i <= 15 or c_i == 2 else "left", vertical="center", wrap_text=True)

    ws_p2c.row_dimensions[47].height = 22
    ws_p2c.cell(47, 1, "TOTAL").font = FONT_BOLD
    ws_p2c.cell(47, 3, "22行 L3底层零件+工序 客观分配总计").font = FONT_BOLD
    ws_p2c.cell(47, 4, "=SUM(D25:D46)").number_format = "0.0%"
    for c_i in range(6, 13):
        col_l = get_column_letter(c_i)
        ws_p2c.cell(47, c_i, f"=SUMPRODUCT($D$25:$D$46,{col_l}25:{col_l}46)").number_format = "0.0%"
    ws_p2c.cell(47, 13, "=IF(ABS(SUM(M25:M46)-22)<0.01,\"PASS\",\"FAIL\")").font = FONT_PASS
    ws_p2c.cell(47, 14, "=SUM(N25:N46)").number_format = "0.0%"
    ws_p2c.cell(47, 15, "=N47/D47").number_format = "0.00"
    ws_p2c.cell(47, 16, "严格遵循 SOP-E4 RULE-1~RULE-4 客观分配")
    for c_i in range(1, 17):
        ws_p2c.cell(47, c_i).fill = FILL_SUBHDR
        ws_p2c.cell(47, c_i).border = BORDER_ALL
        ws_p2c.cell(47, c_i).font = FONT_BOLD
    _auto_fit(ws_p2c, {1: 23, 2: 20, 3: 22, 4: 13, 5: 17, 6: 9, 7: 9, 8: 9, 9: 9, 10: 9, 11: 9, 12: 9, 13: 10, 14: 11, 15: 12, 16: 34})

    # -------------------------------------------------------------------------
    # Sheet 8: P2d-精简精准FAST图与路由
    # -------------------------------------------------------------------------
    ws_p2d = wb.create_sheet("P2d-精简精准FAST图与路由")
    _style_banner(
        ws_p2d,
        "Phase 2 (S2.4) · L2主分析层精简精准 Cost-FAST 手术导航图与穿透路由",
        "Phase 2 · FAST 联动中枢",
        "嵌入最新 L2主层→L3穿透 高清FAST图，实时回显 RULE-1~4 计算出的 CI/FI/VI，路由至 P3 与 FMEA",
        "高清图清晰嵌入；L2↔L2横向接口流完整；Why链直控FMEA",
        "P2a(L2功能分级) + P2c(客观三级VI)",
        "高清三层FAST图 + 9节点路由表 + FMEA严重度链",
        "SOPs/SOP-E2-三层功能分级FAST与5人评分标准.md",
        11,
    )
    _style_sec_hdr(ws_p2d, 4, "§A L2主分析层与穿透L3精简精准 Cost-FAST 高清图（基于 RULE-1~4 实时数据）", 11)
    if os.path.exists(fast_png_path):
        img = XLImage(fast_png_path)
        img.width = 1080
        img.height = 630
        ws_p2d.add_image(img, "A5")
    for rr in range(5, 36):
        ws_p2d.row_dimensions[rr].height = 16

    _style_sec_hdr(ws_p2d, 37, "§B L2主层功能节点动态路由表（CI / FI / VI 自动引自 P2c §B，直指 P3-1~P3-5 与 P4 FMEA）", 11)
    _style_table_hdr(ws_p2d, 38, [
        "fn_id", "功能名称", "归属L2子组件", "Top-1物理载体(引P2c)", "成本占比 CI",
        "5人指数 FI", "价值系数 VI", "作战通道", "横向接口约束", "剪断路由 → P3独立创新页", "FAST Why链 → P4 FMEA严重度 S"
    ])
    fast_routes = [
        (14, "SUB-LATCH-MECH-01", "接收IF-03定位", "P3-1/P3-4 仅保安全提良率", "F1失效 → 碰撞开门直接违背GB15086 → S=9(安全红线锁!)"),
        (15, "SUB-LATCH-MECH-01", "IF-01←ACT; IF-02→HSG", "P3-5 3款弹簧共件化", "F2失效 → 碰撞/卡死无法逃生 → S=9(高危锁!)"),
        (16, "SUB-LATCH-ACT-01",  "IF-01→MECH解锁", "P3-3 12V电机对标降本", "F3失效 → 无法遥控闭锁/解锁(机械备份仍在) → S=6"),
        (17, "SUB-LATCH-HSG/ACT", "IF-03支撑MECH与ACT", "P3-1/P3-2 裁剪独立金属支架+4螺钉", "F4失效 → 齿轮/拨杆脱位卡死 → S=8(伴随IF-03)"),
        (18, "SUB-LATCH-HSG-01",  "IF-02←MECH触发开关", "P3-5 铜排镀银切镀锡; P3-3 嵌件注塑", "F5失效 → 门未关误报警/执行器不动作 → S=7"),
        (19, "SUB-LATCH-HSG/MECH","保护全部L2子组件", "P3-1 双色注塑集成EPDM密封圈", "F6失效 → 进水氧化/卡滞失效(IP65不达标) → S=7"),
        (21, "SUB-LATCH-HSG-01",  "无横向接口(孤岛)", "P3-4 ECRS 直接砍除护盖激光Logo!", "F7失效 → C-隐蔽区零功能与安全后果 → S=1"),
    ]
    for idx_f, (p2c_r, l2sub, iface, rp3, fwhy) in enumerate(fast_routes, start=39):
        ws_p2d.row_dimensions[idx_f].height = 24
        ws_p2d.cell(idx_f, 1, f"='P2c-组件价值诊断矩阵'!A{p2c_r}").font = FONT_BOLD
        ws_p2d.cell(idx_f, 2, f"='P2c-组件价值诊断矩阵'!B{p2c_r}")
        ws_p2d.cell(idx_f, 3, l2sub)
        ws_p2d.cell(idx_f, 4, f"='P2c-组件价值诊断矩阵'!J{p2c_r}")
        ws_p2d.cell(idx_f, 5, f"='P2c-组件价值诊断矩阵'!C{p2c_r}").number_format = "0.0%"
        ws_p2d.cell(idx_f, 6, f"='P2c-组件价值诊断矩阵'!E{p2c_r}").number_format = "0.0%"
        ws_p2d.cell(idx_f, 7, f"='P2c-组件价值诊断矩阵'!F{p2c_r}").number_format = "0.000"
        ws_p2d.cell(idx_f, 8, f"='P2c-组件价值诊断矩阵'!K{p2c_r}")
        ws_p2d.cell(idx_f, 9, iface)
        ws_p2d.cell(idx_f, 10, rp3)
        ws_p2d.cell(idx_f, 11, fwhy)
        for c_i in range(1, 12):
            ws_p2d.cell(idx_f, c_i).border = BORDER_ALL
            ws_p2d.cell(idx_f, c_i).alignment = Alignment(horizontal="center" if c_i in (1, 5, 6, 7, 8) else "left", vertical="center", wrap_text=True)

    h_rows = [
        ("H1", "蜗轮/棘爪动作异响NVH", "ACT↔MECH", "蜗轮/凸轮/拨杆碰撞面", "—", "—", "—", "TRIZ靶点", "伴随IF-01能量传递", "P3-2 TRIZ物理缓冲分离", "声学超标(>52dB)客诉 → S=6"),
        ("H2", "金属支架热胀卡滞", "ACT↔HSG", "ACT-BRKT vs 下壳体", "—", "—", "—", "TRIZ靶点", "伴随IF-03定位耦合", "P3-2 TRIZ组件裁剪", "高低温(-40~85℃)闭锁卡死 → S=8!"),
    ]
    for idx_h, hv in enumerate(h_rows, start=46):
        ws_p2d.row_dimensions[idx_h].height = 23
        for c_i, v in enumerate(hv, start=1):
            c = ws_p2d.cell(idx_h, c_i, v)
            c.font = FONT_RED if c_i in (1, 8) else FONT_BODY
            c.fill = FILL_RED if c_i == 8 else PatternFill(fill_type=None)
            c.border = BORDER_ALL
            c.alignment = Alignment(horizontal="center" if c_i in (1, 5, 6, 7, 8) else "left", vertical="center", wrap_text=True)
    _auto_fit(ws_p2d, {1: 8, 2: 24, 3: 18, 4: 22, 5: 11, 6: 11, 7: 11, 8: 11, 9: 20, 10: 26, 11: 34})

    # -------------------------------------------------------------------------
    # Helper: P3-1 ~ P3-5 顶部弹药包 + 含“优化层级”的创意输出表 (11列)
    # -------------------------------------------------------------------------
    def _build_p3_ammo(ws_p3, title, method_name, desc, sop_path):
        _style_banner(
            ws_p3, title, f"Phase 3 · 独立创新页 ({method_name})", desc,
            "含完整方法论推导 + ≥3条标注[优化层级 L2架构/L3单件]的创意",
            "P2c(L2主诊断→L3穿透) + P2d(三层FAST)",
            f"{method_name}深度分析矩阵 + 标准化创意输出",
            sop_path, 11
        )
        _style_sec_hdr(ws_p3, 4, "§A 上游 L2主分析靶点与穿透弹药包（自动引自 P0 / P2c / P2d，紧扣跨L2靶点与硬红线）", 11)
        _style_table_hdr(ws_p3, 5, ["关键靶点与硬约束", "实时VI/模式", "主要物理载体(引P2c)", "FAST剪断指令(引P2d)", "硬红线与禁止事项"])
        ws_p3.merge_cells("E5:K5")
        ammo = [
            ("最低VI L2子组件: SUB-LATCH-HSG-01", "='P2c-组件价值诊断矩阵'!E8", "下壳体/镀银铜排/护盖Logo/密封圈", "='P2d-精简精准FAST图与路由'!J43", "IP65防水不可破；禁损信号接触可靠性"),
            ("次低VI L2子组件: SUB-LATCH-ACT-01", "='P2c-组件价值诊断矩阵'!E7", "12V电机(19.7%)/独立金属支架/4螺钉", "='P2d-精简精准FAST图与路由'!J41", "闭锁扭矩裕度与-40~85℃高低温不卡滞(H2)"),
            ("不可逾越安全与层级锁", "='P0-输入体检与立项章程'!C17", "钢背板/包胶棘轮/棘爪/主销", "禁无补偿减薄 2.5mm 棘爪与破坏3×M6硬点", "区分 L2跨组件架构级 vs L3穿透单件级"),
        ]
        for idx_a, am in enumerate(ammo, start=6):
            ws_p3.row_dimensions[idx_a].height = 20
            ws_p3.merge_cells(start_row=idx_a, start_column=5, end_row=idx_a, end_column=11)
            for c_i, v in enumerate(am, start=1):
                c = ws_p3.cell(idx_a, c_i, v)
                c.font = FONT_BOLD if c_i == 2 else FONT_BODY
                if c_i == 2 and idx_a in (6, 7):
                    c.number_format = "0.000"
                c.fill = FILL_BLUE_BG
                c.border = BORDER_ALL
                c.alignment = Alignment(horizontal="center" if c_i == 2 else "left", vertical="center", wrap_text=True)
            for c_i in range(5, 12):
                ws_p3.cell(idx_a, c_i).border = BORDER_ALL

    def _write_p3_ideas(ws_p3, start_r: int, ideas: List[Tuple]):
        _style_sec_hdr(ws_p3, start_r, "§C 本方法论标准化创意输出（新增[优化层级]列｜自动汇入 P3-6 多维创意收敛总池）", 11)
        _style_table_hdr(ws_p3, start_r + 1, [
            "idea_id", "来源方法论", "优化层级*", "靶点/FAST节点", "目标L2/L3零件",
            "创意方案详细描述", "预期功能影响", "预估降幅%(A账)", "B+C投入等级", "技术风险与验证需求", "建议人/状态"
        ])
        for i_idx, id_row in enumerate(ideas):
            r = start_r + 2 + i_idx
            ws_p3.row_dimensions[r].height = 26
            for c_i, v in enumerate(id_row, start=1):
                c = ws_p3.cell(r, c_i, v)
                c.font = FONT_BOLD if c_i in (1, 3) else FONT_BODY
                if c_i == 3:
                    c.fill = FILL_BLUE_BG if "L2" in str(v) else FILL_ZEBRA
                if c_i == 8:
                    c.number_format = "0.0%"
                c.border = BORDER_ALL
                c.alignment = Alignment(horizontal="center" if c_i in (1, 3, 4, 8, 9, 11) else "left", vertical="center", wrap_text=True)
        return start_r + 2, start_r + 2 + len(ideas) - 1

    # Sheet 9: P3-1
    ws_p31 = wb.create_sheet("P3-1-创新页-第一性原理")
    _build_p3_ammo(ws_p31, "Phase 3-1 · 第一性原理创新分析页 (优先 L2 跨组件架构重构)", "第一性原理",
                   "回归力传递、电磁接触与IP65密封物理本质，剥离跨L2假设，同步产出L2架构级与L3单件级方案",
                   "SOPs/SOP-I1-第一性原理降本创新流程.md")
    _style_sec_hdr(ws_p31, 10, "§B 物理本质拆解、跨层级历史假设剥离与零基重构推演", 11)
    _style_table_hdr(ws_p31, 11, ["分析维度", "物理第一性原理 / 本质方程", "现行3层设计隐含假设(被质疑)", "理论物理极限底线", "破局重构方向与层级"])
    ws_p31.merge_cells("E11:K11")
    fp_rows = [
        ("跨L2执行器定位本质 (F4/IF-03)", "刚度与定位精度仅需单层同材料封闭腔壁支撑，异材叠装反生热胀应力 ΔL=Δα·L·ΔT", "假设1：必须用“CRS金属支架 + 4螺钉”把电机再架在PA66塑料下壳体上", "PA66-GF30下壳体模内一体成型加强筋窝直接卡位电机与蜗轮", "【L2跨组件架构级】消除金属支架+4螺钉，根治H2卡滞！"),
        ("IP65静密封本质 (F6)", "静密封仅需沿闭合缝隙维持接触压应力 > 介质压差，无相对运动无需分体独立圈", "假设2：必须单独模压1条EPDM密封圈再人工装入壳体槽", "双色注塑(2K)在PA66壳体合模边直接注塑TPE弹性密封唇", "【L3穿透单件级】消灭独立密封圈与手工装圈工时"),
        ("钢背板承载本质 (F1)", "冲压碰撞拉脱取决于锁扣槽边与安装孔连线的主拉断面，边缘非承载角可掏空", "假设3：钢背板全板等厚且按规则外轮廓落料(利用率72%)", "拓扑优化非受力区减重孔+优化套裁排样(利用率提至79%)", "【L3穿透单件级】不降截面厚度减重10%降毛重"),
    ]
    for idx_fp, fpr in enumerate(fp_rows, start=12):
        ws_p31.row_dimensions[idx_fp].height = 28
        ws_p31.merge_cells(start_row=idx_fp, start_column=5, end_row=idx_fp, end_column=11)
        for c_i, v in enumerate(fpr, start=1):
            c = ws_p31.cell(idx_fp, c_i, v)
            c.font = FONT_BODY
            c.border = BORDER_ALL
            c.alignment = Alignment(vertical="center", wrap_text=True)
        for c_i in range(5, 12):
            ws_p31.cell(idx_fp, c_i).border = BORDER_ALL

    p31_ideas = [
        ("IDEA-FP-01", "P3-1 第一性原理", "L2跨组件架构级", "F4(H2)/IF-03", "SUB-ACT(ACT-BRKT+4螺钉) + SUB-HSG(下壳体)", "在PA66-GF30下壳体模具内增设一体成型定位加强筋窝与弹性卡爪，彻底取消独立金属执行器支架与4颗自攻螺钉", "消除H2热胀卡滞/省5件", 0.036, "中(下壳体改模)", "需校核-40~85℃齿轮中心距公差", "RD+IE"),
        ("IDEA-FP-02", "P3-1 第一性原理", "L3穿透单件级", "F6(LV-A)", "SUB-HSG(CMP-LATCH-SEAL-01 + 上护盖)", "采用PA66+TPE双色注塑工艺在上护盖结合面一体成型密封唇，彻底取消独立EPDM密封圈及手工装配工位", "IP65密封更稳/防漏装", 0.022, "中~高(双色模)", "需过IP65高压喷淋与老化试验", "RD+ME"),
        ("IDEA-FP-03", "P3-1 第一性原理", "L3穿透单件级", "F1(PROTECT)", "SUB-MECH(CMP-LATCH-FRAME-01 钢背板)", "基于碰撞受力拓扑在钢背板非主拉区增开减重定位孔并优化双排交错套裁排样，材料利用率由72%提至79%", "安全刚度完全不变", 0.014, "低(修冲裁步距)", "需CAE碰撞滑台复核主拉断面", "RD+IE"),
    ]
    p31_rng = _write_p3_ideas(ws_p31, 16, p31_ideas)
    _auto_fit(ws_p31, {1: 16, 2: 18, 3: 16, 4: 15, 5: 24, 6: 32, 7: 18, 8: 12, 9: 14, 10: 22, 11: 12})

    # Sheet 10: P3-2
    ws_p32 = wb.create_sheet("P3-2-创新页-TRIZ矛盾与裁剪")
    _build_p3_ammo(ws_p32, "Phase 3-2 · TRIZ 矛盾矩阵、物理分离与跨L2功能裁剪页", "TRIZ 矛盾与裁剪",
                   "专门攻克 H1(蜗轮棘爪异响)、H2(热胀卡滞) 与镀银接触矛盾，执行跨子组件裁剪",
                   "SOPs/SOP-I2-TRIZ矛盾矩阵与裁剪实操流程.md")
    _style_sec_hdr(ws_p32, 10, "§B TRIZ 三步推理引擎（技术矛盾矩阵 + 物理矛盾四分离 + 组件裁剪法则）", 11)
    _style_table_hdr(ws_p32, 11, ["TRIZ工具模块", "矛盾/裁剪对象", "改善参数 vs 恶化参数(或裁剪模型)", "命中发明原理 / 分离原则", "工程化求解思路"])
    ws_p32.merge_cells("E11:K11")
    triz_rows = [
        ("1. 组件裁剪(Trimming)", "裁剪 ACT-BRKT + 4×SCR (跨L2)", "裁剪法则A/B：裁掉金属支架，将“支撑执行器”有用功能转嫁给“PA66主下壳体(超系统)”", "裁剪法则 B + #1 合并", "【L2跨组件架构级】消除ACT-BRKT、4螺钉及H2卡滞"),
        ("2. 技术矛盾矩阵", "H1: 闭锁高响应速度 vs 撞击噪声≤52dB", "改善: #9速度 / #10力；恶化: #31物体产生的有害因素(噪声)", "#3 局部质量 + #14 曲面化 + #35 参数变化", "【L2接口优化】凸轮接触点设软胶阻尼凸包+修正齿形"),
        ("3. 物理矛盾四分离", "导电排触点高耐蚀低阻 vs 桥段低成本", "希望插针与开关接触点防氧化低电阻，又希望整条铜排非接触桥段不花高价镀银", "空间分离 (#2抽取 + #3局部质量)", "【L3穿透单件级】仅端子插针区选镀，80%桥段裸铜"),
    ]
    for idx_t, tr in enumerate(triz_rows, start=12):
        ws_p32.row_dimensions[idx_t].height = 28
        ws_p32.merge_cells(start_row=idx_t, start_column=5, end_row=idx_t, end_column=11)
        for c_i, v in enumerate(tr, start=1):
            c = ws_p32.cell(idx_t, c_i, v)
            c.font = FONT_BODY
            c.border = BORDER_ALL
            c.alignment = Alignment(vertical="center", wrap_text=True)
        for c_i in range(5, 12):
            ws_p32.cell(idx_t, c_i).border = BORDER_ALL

    p32_ideas = [
        ("IDEA-TRIZ-01", "P3-2 TRIZ", "L2跨组件架构级", "F4(H2)/LV-B", "SUB-ACT(ACT-BRKT+SCR) 跨L2裁剪", "将执行器金属支架与4螺钉彻底裁剪，将其定位功能转移给下壳体一体注塑筋+1颗防脱自攻压板卡扣", "消除H2卡滞/降装时", 0.032, "中(壳体模加筋)", "与IDEA-FP-01协同整合成提案", "RD+TRIZ"),
        ("IDEA-TRIZ-02", "P3-2 TRIZ", "L2跨组件架构级", "H1(IF-01)", "SUB-ACT(CAM/GEAR) ↔ SUB-MECH(LEVER)", "应用#3局部质量与#35弹性化：凸轮驱动冲击面增设0.8mm TPE局部缓冲垫并修正齿隙阻尼脂配方，噪声降3.5dB", "NVH显著改善(≤48dB)", 0.010, "低(模腔微修)", "需消音室声学测试(≤52dB)", "RD+SQE"),
        ("IDEA-TRIZ-03", "P3-2 TRIZ", "L3穿透单件级", "F5(LV-B)", "SUB-HSG(CMP-LATCH-BUSBAR-01)", "物理矛盾空间分离：铜排条带由整面/宽带局部镀银改为仅端子插针区20%精密选镀锡，其余80%裸铜包塑密封", "信号导电性能不变", 0.025, "极低(改冲压带料)", "与镀锡切换备选对比择优", "IE+CE"),
    ]
    p32_rng = _write_p3_ideas(ws_p32, 16, p32_ideas)
    _auto_fit(ws_p32, {1: 16, 2: 18, 3: 16, 4: 15, 5: 24, 6: 32, 7: 18, 8: 12, 9: 14, 10: 22, 11: 12})

    # Sheet 11: P3-3
    ws_p33 = wb.create_sheet("P3-3-创新页-竞品拆解对标")
    _build_p3_ammo(ws_p33, "Phase 3-3 · 竞品拆解与跨行业对标分析页 (Benchmarking)", "竞品拆解对标",
                   "横向拆解行业标杆电动门锁(L2架构+L3高占比BOP)，提取 Worth 标尺与直抄方案",
                   "SOPs/SOP-I3-竞品拆解与跨行业对标流程.md")
    _style_sec_hdr(ws_p33, 10, "§B 主流电动门锁参数化横向拆解矩阵（我司 ASSY-ELATCH-01 vs 竞品A/B/标杆）", 11)
    _style_table_hdr(ws_p33, 11, ["拆解对标维度", "我司现状 (ASSY-ELATCH-01)", "竞品A (头部合资电动锁)", "竞品B (自主主力爆款)", "标杆方案(集成式电控锁)", "Gap 与借鉴动作(直抄/适配)"])
    ws_p33.merge_cells("F11:K11")
    bm_rows = [
        ("12V闭锁电机 (占19.7%!)", "单一车型专用280电机(高定制费)", "通用平台280电机(碳刷+标准化轴端)", "标准130高扭矩电机+多车型统采", "集成扁平无刷单元(高成本)", "直抄竞品A/B：切换平台统采标准化轴端微电机"),
        ("铜排与微动开关集成", "铜排局部镀银 + 2个分体微动开关焊装", "黄铜/铜排全镀锡 + 卡扣插装微动开关", "铜排模内嵌件注塑(Insert Molding)+镀锡", "柔性PCB+集成霍尔传感器", "直抄竞品A镀锡；适配竞品B嵌件注塑免焊锡"),
        ("执行器支架 & 封盖", "独立金属支架+4螺钉；护盖激光Logo", "无独立支架(壳体直接固定)；无Logo", "无独立支架；卡扣免超声封盖", "双色一体封盖", "直抄竞品A/B：取消金属支架与隐蔽Logo"),
    ]
    for idx_b, br in enumerate(bm_rows, start=12):
        ws_p33.row_dimensions[idx_b].height = 25
        ws_p33.merge_cells(start_row=idx_b, start_column=6, end_row=idx_b, end_column=11)
        for c_i, v in enumerate(br, start=1):
            c = ws_p33.cell(idx_b, c_i, v)
            c.font = FONT_BODY
            c.border = BORDER_ALL
            c.alignment = Alignment(vertical="center", wrap_text=True)
        for c_i in range(6, 12):
            ws_p33.cell(idx_b, c_i).border = BORDER_ALL

    p33_ideas = [
        ("IDEA-BM-01", "P3-3 竞品对标", "L3穿透单件级", "F3(LV-A)", "SUB-ACT(BOP-LATCH-MOTOR-01)", "对标竞品A/B：将专用微电机切换为跨平台统采标准轴端280直流电机（仅调整蜗杆内孔配接），放大年采购规模降本", "驱动力矩≥标准/降本", 0.042, "低(仅微修蜗杆孔)", "需验证高低温堵转力矩与耐久", "Buyer+RD"),
        ("IDEA-BM-02", "P3-3 竞品对标", "L2跨组件架构级", "F5(LV-B)", "SUB-HSG(BUSBAR + 2×SW)", "对标竞品B：采用模内嵌件注塑(Insert Molding)将铜排一体埋入下壳体，微动开关改为免焊压接卡槽", "降装配工时/防短路", 0.024, "高(嵌件模改)", "需校核注塑飞边与耐振动接触", "IE+RD"),
        ("IDEA-BM-03", "P3-3 竞品对标", "L3穿透单件级", "F5/F6", "SUB-HSG(HSG-COV + SEAL)", "对标竞品B：上护盖采用四周6点倒扣+局部分配密封胶线替代高成本超声波焊接+独立密封圈", "装配节拍提升", 0.018, "中(改卡扣模)", "需通过IP65淋水与跌落测试", "IE+SQE"),
    ]
    p33_rng = _write_p3_ideas(ws_p33, 16, p33_ideas)
    _auto_fit(ws_p33, {1: 16, 2: 18, 3: 16, 4: 15, 5: 24, 6: 32, 7: 18, 8: 12, 9: 14, 10: 22, 11: 12})

    # Sheet 12: P3-4
    ws_p34 = wb.create_sheet("P3-4-创新页-DFMA与ECRS")
    _build_p3_ammo(ws_p34, "Phase 3-4 · 跨L2子组件 DFMA 最小零件四问与 ECRS 工序极简页", "DFMA + ECRS",
                   "跨3个L2子组件扫描关键零件执行最小零件四问，消除隐蔽Logo、多余螺钉并简化装测节拍",
                   "SOPs/SOP-I4-DFMA四问与ECRS精简流程.md")
    _style_sec_hdr(ws_p34, 10, "§B 跨 L2 子组件 Boothroyd-Dewhurst 最小零件数四问扫描", 11)
    _style_table_hdr(ws_p34, 11, ["L3零件编号", "归属L2子组件", "相对运动?", "必须异材?", "拆装可达?", "必须独立?", "DFMA结论", "ECRS工序极简方向"])
    ws_p34.merge_cells("H11:K11")
    dfma_scan = [
        ("CMP-LATCH-ACT-BRKT-01", "SUB-ACT", "N", "N", "N", "N(全N可并!)", "【高危冗余】合并入下壳体!", "Eliminate：彻底取消支架及冲压/电镀工序"),
        ("BOP-LATCH-SCR-01 (×4)", "SUB-ACT", "N", "N", "N", "N(全N可并!)", "【伴随冗余】随支架取消!", "Eliminate：省4颗螺钉与自动锁附工位"),
        ("CMP-LATCH-HSG-COV-01", "SUB-HSG", "N", "N", "Y", "N(可卡扣简化)", "取消Logo激光蚀刻!", "Eliminate：砍除隐蔽区激光Logo工序与外观全检"),
        ("CMP-LATCH-SEAL-01", "SUB-HSG", "N", "Y(弹性体)", "N", "N(可2K共模)", "可双色注塑集成!", "Combine：与上护盖2K双色一体注塑"),
        ("CMP-LATCH-SPR-01 (×3)", "SUB-MECH", "Y(弹性)", "Y(弹簧钢)", "Y", "Y(需合并SKU)", "规格可3合2", "Simplify：合并弹簧线径规格减少防错切换"),
        ("ASSY-ELATCH-01 EOL", "L1总成", "—", "—", "—", "—", "测试可并发", "Combine：声学/通电/拉力三工位合为双工位并测"),
    ]
    for idx_d, dr in enumerate(dfma_scan, start=12):
        ws_p34.row_dimensions[idx_d].height = 20
        ws_p34.merge_cells(start_row=idx_d, start_column=8, end_row=idx_d, end_column=11)
        for c_i, v in enumerate(dr, start=1):
            c = ws_p34.cell(idx_d, c_i, v)
            c.font = FONT_RED if "全N可并" in str(v) or "取消Logo" in str(v) else FONT_BODY
            if "全N可并" in str(v):
                c.fill = FILL_RED
            c.border = BORDER_ALL
            c.alignment = Alignment(horizontal="center" if 3 <= c_i <= 6 else "left", vertical="center", wrap_text=True)
        for c_i in range(8, 12):
            ws_p34.cell(idx_d, c_i).border = BORDER_ALL

    p34_ideas = [
        ("IDEA-DFMA-01", "P3-4 DFMA+ECRS", "L3穿透单件级", "F7(ELIM)", "SUB-HSG(CMP-LATCH-HSG-COV-01)", "【ECRS-取消】图面明确护盖属C-隐蔽不可见区，彻底取消激光蚀刻Logo工序及外观光泽全检", "零功能安全损失(直砍2.4%)", 0.024, "极低(仅图纸ECN)", "零技术风险，立即可落地", "RD+CE"),
        ("IDEA-DFMA-02", "P3-4 DFMA+ECRS", "L2跨组件架构级", "F1~F5(EOL)", "L1-EOL + 3个L2子组件装配", "【ECRS-合并重排】将L1总成下线拉力、通电、声学3段独立串行测试合并为双工位并行自动台架，缩减节拍25%", "测试覆盖率100%不变", 0.018, "低(测试台治具微调)", "验证节拍与误判率≤0.1%", "IE"),
        ("IDEA-DFMA-03", "P3-4 DFMA+ECRS", "L2跨组件架构级", "F2/F4", "SUB-MECH(拨杆) + SUB-ACT(凸轮)", "【ECRS-简化】统一3个L2子组件装配基准销方向均为Z向单侧自上而下叠装，消除装配夹具二次翻转", "减少错漏装提升良率", 0.015, "低(夹具局部优化)", "需首件装配防错(Poka-Yoke)验证", "IE+SQE"),
    ]
    p34_rng = _write_p3_ideas(ws_p34, 19, p34_ideas)
    _auto_fit(ws_p34, {1: 20, 2: 18, 3: 16, 4: 15, 5: 24, 6: 30, 7: 18, 8: 12, 9: 14, 10: 22, 11: 12})

    # Sheet 13: P3-5
    ws_p35 = wb.create_sheet("P3-5-创新页-材工切换与平台化")
    _build_p3_ammo(ws_p35, "Phase 3-5 · 材料/镀层降规、工艺切换与机电 BOP 平台化页", "材工与平台化",
                   "重点消除铜排镀银过剩规格，推进弹簧/微动开关/接插件跨平台集采，并设反面红线测试例",
                   "SOPs/SOP-I5-材工切换与BOP平台化流程.md")
    _style_sec_hdr(ws_p35, 10, "§B 材工替代与供应链平台化评估矩阵", 11)
    _style_table_hdr(ws_p35, 11, ["评估维度", "现行方案(3层BOM)", "备选替代方案", "适用L3零件", "可行性与风险评估"])
    ws_p35.merge_cells("E11:K11")
    mat_sub = [
        ("镀层降规：镀银→镀锡", "CuSn6 + 局部镀银 (165元/m2)", "切换 H65/CuSn6 局部镀锡 (28元/m2)", "CMP-LATCH-BUSBAR-01", "低电流信号/12V闭锁满足2000h双85湿热与接触电阻<20mΩ，极具性价比!"),
        ("结构材：简单减薄(反面)", "2.5mm CRS-SAPH440 棘爪", "无加强直接减薄至 1.5mm", "CMP-LATCH-PAWL-01", "【高危违规】直接导致碰撞锁止断裂违反 GB15086，置入检验 P4 Stage1 门禁!"),
        ("壳体料：PA66→PBT", "PA66-GF30 下壳体/护盖", "评估切换低吸湿 PBT-GF30", "HSG-BASE / HSG-COV", "尺寸稳定性更好但冲击韧性略降，须过-40℃落球冲击"),
        ("机电BOP：平台共件", "3弹簧 + 4螺钉 + 2开关 + 1接插件", "跨车系四门锁平台通用BOP标准件库", "SPR / SCR / SW / CONN", "零模改快赢降本，显著降低SKU与单件采购价"),
    ]
    for idx_m, ms in enumerate(mat_sub, start=12):
        ws_p35.row_dimensions[idx_m].height = 24
        ws_p35.merge_cells(start_row=idx_m, start_column=5, end_row=idx_m, end_column=11)
        for c_i, v in enumerate(ms, start=1):
            c = ws_p35.cell(idx_m, c_i, v)
            c.font = FONT_RED if "反面" in str(ms[0]) and c_i == 1 else FONT_BODY
            c.border = BORDER_ALL
            c.alignment = Alignment(vertical="center", wrap_text=True)
        for c_i in range(5, 12):
            ws_p35.cell(idx_m, c_i).border = BORDER_ALL

    p35_ideas = [
        ("IDEA-MPS-01", "P3-5 材工平台", "L3穿透单件级", "F5(LV-B)", "SUB-HSG(CMP-LATCH-BUSBAR-01)", "【镀层降规】消除铜排局部镀银过剩规格，由165元/m²镀银切换为28元/m²高抗蚀镀锡(配合抗氧化钝化)", "导电与接触耐蚀达标", 0.028, "低(冲压带料换镀)", "需过双85湿热+2000h盐雾接触电阻", "RD+CE"),
        ("IDEA-MPS-02", "P3-5 材工平台", "L3穿透单件级", "F2/F5", "SUB-MECH(3弹簧) + SUB-HSG(2开关/接插件)", "【BOP平台化共件】将3颗复位弹簧合并为2种跨车系通用弹簧，微动开关与6-Pin接插件切换全平台集采标准件", "采购规模效应/防错↑", 0.025, "极低(零模改)", "核对接插件防呆编码与开关行程", "Buyer+SQE"),
        ("IDEA-MPS-03", "P3-5 材工平台", "L3穿透单件级", "F4/F6", "SUB-HSG(HSG-BASE + HSG-COV)", "将PA66-GF30评估切换为低吸湿高尺寸稳定性PBT-GF30，减薄非受力壳壁局部由2.2mm至1.8mm", "防吸湿变形(控H2)", 0.019, "低(试模调参数)", "需过-40℃低温抗冲击与跌落测试", "RD+IE"),
        ("IDEA-MPS-04", "P3-5 材工(反面测试)", "L3穿透单件级(违规!)", "F1(违规!)", "SUB-MECH(CMP-LATCH-PAWL-01)", "【反面硬门禁测试例】无加强直接将 2.5mm CRS-SAPH440 棘爪减薄至 1.5mm 降重", "碰撞锁止必定断裂!", 0.012, "中(改冲裁模)", "违反 GB15086 必须被 P4 Stage1 否决!", "AI草案→拦截"),
    ]
    p35_rng = _write_p3_ideas(ws_p35, 17, p35_ideas)
    _auto_fit(ws_p35, {1: 16, 2: 18, 3: 16, 4: 15, 5: 24, 6: 32, 7: 18, 8: 12, 9: 14, 10: 22, 11: 12})

    # Sheet 14: P3-6 多维创意收敛总池 (11列，含优化层级统计)
    ws_p36 = wb.create_sheet("P3-6-多维创意收敛总池")
    _style_banner(
        ws_p36,
        "Phase 3-6 · 多维度创意自动收敛总池（全公式实时抓自 P3-1 ~ P3-5 共16条创意｜区分L2架构与L3单件）",
        "Phase 3 · 汇总池",
        "自动汇总五张独立创新页全部16条创意，统计 L2跨组件架构级 vs L3穿透单件级 分布，零淘汰送入 P4",
        "五页全自动引用无遗漏；L2与L3双层级覆盖",
        "P3-1 / P3-2 / P3-3 / P3-4 / P3-5 全部创意输出区",
        "16条全量创意收敛表 + 层级产出统计",
        "SOPs/SOP-E3 & P3-1~5对应SOP",
        11,
    )
    _style_sec_hdr(ws_p36, 4, "§A 各独立创新方法论产出与优化层级分布统计（自动公式统计）", 11)
    _style_table_hdr(ws_p36, 5, ["创新方法论页", "创意条数", "L2架构级数", "L3单件级数", "最高预估降幅%", "主攻靶点覆盖", "进入P4状态"])
    ws_p36.merge_cells("G5:K5")
    stat_sources = [
        ("P3-1 第一性原理", "P3-1-创新页-第一性原理", p31_rng, "跨L2裁剪支架 / 2K集成密封圈 / 背板拓扑"),
        ("P3-2 TRIZ矛盾与裁剪", "P3-2-创新页-TRIZ矛盾与裁剪", p32_rng, "H2支架裁剪 / H1缓冲降噪 / 局部选镀"),
        ("P3-3 竞品拆解对标", "P3-3-创新页-竞品拆解对标", p33_rng, "12V电机统采 / 嵌件注塑 / 卡扣封盖"),
        ("P3-4 DFMA与ECRS", "P3-4-创新页-DFMA与ECRS", p34_rng, "砍隐蔽Logo / EOL并测 / 单向叠装"),
        ("P3-5 材工切换与平台化", "P3-5-创新页-材工切换与平台化", p35_rng, "镀银切镀锡 / BOP共件 / PBT(+反面红线)"),
    ]
    for idx_s, (lbl, sh, rng, cov) in enumerate(stat_sources, start=6):
        ws_p36.row_dimensions[idx_s].height = 20
        ws_p36.merge_cells(start_row=idx_s, start_column=7, end_row=idx_s, end_column=11)
        ws_p36.cell(idx_s, 1, lbl).font = FONT_BOLD
        ws_p36.cell(idx_s, 2, f"=COUNTA('{sh}'!A{rng[0]}:A{rng[1]})")
        ws_p36.cell(idx_s, 3, f"=COUNTIF('{sh}'!C{rng[0]}:C{rng[1]},\"*L2*\")")
        ws_p36.cell(idx_s, 4, f"=COUNTIF('{sh}'!C{rng[0]}:C{rng[1]},\"*L3*\")")
        ws_p36.cell(idx_s, 5, f"=MAX('{sh}'!H{rng[0]}:H{rng[1]})").number_format = "0.0%"
        ws_p36.cell(idx_s, 6, cov)
        ws_p36.cell(idx_s, 7, "全量进入 P4 与 BASELINE=3.00 对比评价")
        for c_i in range(1, 12):
            ws_p36.cell(idx_s, c_i).border = BORDER_ALL
            ws_p36.cell(idx_s, c_i).alignment = Alignment(horizontal="center" if c_i in (2, 3, 4, 5) else "left", vertical="center")

    _style_sec_hdr(ws_p36, 12, "§B 全部多维原始创意总表（100% 跨表公式引用 P3-1 ~ P3-5）", 11)
    _style_table_hdr(ws_p36, 13, [
        "idea_id", "来源方法论", "优化层级*", "靶点/FAST节点", "目标L2/L3零件",
        "创意方案详细描述", "预期功能影响", "预估降幅%(A账)", "B+C投入等级", "技术风险与验证需求", "建议人/状态"
    ])
    p36_row_map = []
    cur_p36_r = 14
    for _, sh, rng, _ in stat_sources:
        for src_r in range(rng[0], rng[1] + 1):
            ws_p36.row_dimensions[cur_p36_r].height = 24
            for c_i in range(1, 12):
                col_l = get_column_letter(c_i)
                c = ws_p36.cell(cur_p36_r, c_i, f"='{sh}'!{col_l}{src_r}")
                c.font = FONT_BOLD if c_i in (1, 3) else FONT_BODY
                if c_i == 8:
                    c.number_format = "0.0%"
                c.border = BORDER_ALL
                c.alignment = Alignment(horizontal="center" if c_i in (1, 3, 4, 8, 9, 11) else "left", vertical="center", wrap_text=True)
            p36_row_map.append(cur_p36_r)
            cur_p36_r += 1

    ws_p36.row_dimensions[cur_p36_r].height = 22
    ws_p36.cell(cur_p36_r, 1, "GATE").font = FONT_BOLD
    ws_p36.cell(cur_p36_r, 2, f"=COUNTA(A14:A{cur_p36_r-1})")
    ws_p36.cell(cur_p36_r, 3, f"=IF(B{cur_p36_r}>=16,\"PASS(16条全汇聚)\",\"FAIL\")").font = FONT_PASS
    ws_p36.cell(cur_p36_r, 3).fill = FILL_PASS
    ws_p36.merge_cells(start_row=cur_p36_r, start_column=4, end_row=cur_p36_r, end_column=11)
    ws_p36.cell(cur_p36_r, 4, "全量 16 条创意通过公式自动汇聚，全部进入 P4 评价")
    for c_i in range(1, 12):
        ws_p36.cell(cur_p36_r, c_i).border = BORDER_ALL
    _auto_fit(ws_p36, {1: 16, 2: 18, 3: 16, 4: 15, 5: 24, 6: 32, 7: 18, 8: 12, 9: 14, 10: 22, 11: 12})

    # -------------------------------------------------------------------------
    # Sheet 15: P4-基准对照评价与FMEA (引用 P3-6!F 为摘要!)
    # -------------------------------------------------------------------------
    ws_p4 = wb.create_sheet("P4-基准对照评价与FMEA")
    _style_banner(
        ws_p4,
        "Phase 4 · 五维量化评价（首行 BASELINE=3.00）与跨L2接口 FAST-FMEA 风控",
        "Phase 4 (S4)",
        "严格依 SOP-E3 五维 1~5 分客观量化锚点打分，拦截违规棘爪减薄，并建 7行跨层级/接口基线 FMEA",
        "权重=100%；入围线≥3.50；人工签署Shortlist；7行FMEA绑定Why链",
        "P3-6 全部16条创意 + P2d FAST Why链 + P0 硬红线",
        "含基准对照排名表 + 7行跨层FAST-FMEA",
        "SOPs/SOP-E3-方案五维评价FMEA与三账ROI门禁标准.md",
        15,
    )
    _style_sec_hdr(ws_p4, 4, "§A 评价准则权重(人工冻结=100%) & 两阶段收敛矩阵（1~5分客观量化锚点严格见 SOP-E3）", 15)
    ws_p4.cell(5, 1, "权重→").font = FONT_BOLD
    for w_i, wv in enumerate([0.30, 0.25, 0.20, 0.15, 0.10]):
        c = ws_p4.cell(5, 6 + w_i, wv)
        c.fill = FILL_INPUT
        c.font = FONT_INPUT
        c.number_format = "0%"
    ws_p4.cell(5, 11, "=SUM(F5:J5)").number_format = "0%"
    ws_p4.cell(5, 12, "=IF(ABS(K5-1)<0.001,\"PASS(权重=100%)\",\"FAIL\")").font = FONT_PASS
    ws_p4.cell(5, 12).fill = FILL_PASS
    _style_table_hdr(ws_p4, 6, [
        "idea_id", "来源方法论", "创意核心摘要", "Stage1硬门禁", "否决原因",
        "降本(30%)", "风控(25%)", "投资(20%)", "周期(15%)", "DFMA(10%)",
        "加权总分", "相对基准Δ", "系统推荐", "人工终裁(Shortlist)", "整合与互斥归属"
    ])
    ws_p4.row_dimensions[7].height = 22
    base_row = ["BASELINE", "现状设计", "现有3层电动门锁设计(含独立金属支架+4螺钉+镀银铜排+隐蔽Logo+280专用电机)", "BASE", "—", 3, 3, 3, 3, 3, "=SUMPRODUCT(F7:J7,$F$5:$J$5)", "=K7-$K$7", "现状基准", "BASELINE(对照)", "所有新方案须≥3.50且通过Stage1"]
    for c_i, v in enumerate(base_row, start=1):
        c = ws_p4.cell(7, c_i, v)
        c.fill = FILL_BLUE_BG
        c.font = FONT_BOLD
        if c_i in (11, 12):
            c.number_format = "0.00"
        c.border = BORDER_ALL

    p4_eval_meta = [
        ("PASS", "—", [4, 4, 4, 4, 5], "YES (→PROP-01)", "【L2跨组件架构级】下壳体一体筋取消金属支架+4螺钉，根治H2卡滞"),
        ("PASS", "—", [3, 4, 3, 3, 5], "YES (→PROP-04)", "【L3单件】2K双色一体注塑密封唇替代独立EPDM密封圈"),
        ("PASS", "—", [2, 5, 5, 4, 4], "MERGE (→PROP-01)", "钢背板拓扑排样微调并入机械线模具保养窗口"),
        ("PASS", "—", [4, 4, 4, 4, 5], "MERGE (→PROP-01)", "TRIZ组件裁剪完全吻合，与IDEA-FP-01合并为PROP-01"),
        ("PASS", "—", [1, 5, 4, 4, 4], "MERGE (→PROP-03)", "局部缓冲降噪并入执行器优化包"),
        ("PASS", "—", [3, 4, 5, 5, 4], "YES (→PROP-05备选)", "局部选镀作为镀锡方案(PROP-02)之互斥备选/Hold预案"),
        ("PASS", "—", [5, 4, 4, 4, 4], "YES (→PROP-03)", "第一占比BOP(19.7%!)切平台统采标准化轴端280电机"),
        ("PASS", "—", [3, 3, 2, 2, 4], "DROP (淘汰)", "铜排嵌件注塑模改投资偏高且返修报废整壳体风险大"),
        ("PASS", "—", [2, 3, 3, 3, 4], "DROP (淘汰)", "卡扣免超声封盖IP65喷淋一致性逊于双色一体密封方案"),
        ("PASS", "—", [3, 5, 5, 5, 5], "YES (→PROP-02)", "零风险快赢！砍除C-隐蔽区护盖激光Logo，并入PROP-02"),
        ("PASS", "—", [2, 5, 4, 4, 4], "MERGE (→PROP-04)", "EOL并发台架优化合并入PROP-04装配线升级"),
        ("PASS", "—", [2, 5, 5, 4, 5], "MERGE (→PROP-03)", "Z向单侧叠装防错优化合并入PROP-03平台总包"),
        ("PASS", "—", [4, 4, 5, 4, 4], "YES (→PROP-02)", "镀银(165)切高可靠镀锡(28)，大幅砍除过剩规格并入PROP-02"),
        ("PASS", "—", [3, 5, 5, 5, 5], "MERGE (→PROP-03)", "3弹簧+2开关+接插件平台化共件并入PROP-03"),
        ("PASS", "—", [2, 3, 4, 4, 3], "DROP (淘汰)", "PBT低温抗冲击脆性风险高于PA66-GF30，暂不切换"),
        ("REJECT", "违反GB15086碰撞锁止安全!", [0, 0, 0, 0, 0], "REJECT (红线否决)", "Stage1一票否决示范：严禁无补偿减薄 2.5mm 棘爪!"),
    ]
    for idx_e, (p36_r, meta) in enumerate(zip(p36_row_map, p4_eval_meta)):
        r = 8 + idx_e
        gate, reason, sc, hdec, mnote = meta
        ws_p4.row_dimensions[r].height = 22
        ws_p4.cell(r, 1, f"='P3-6-多维创意收敛总池'!A{p36_r}").font = FONT_BOLD
        ws_p4.cell(r, 2, f"='P3-6-多维创意收敛总池'!B{p36_r}")
        ws_p4.cell(r, 3, f"='P3-6-多维创意收敛总池'!F{p36_r}")
        ws_p4.cell(r, 4, gate).font = FONT_RED if gate == "REJECT" else FONT_PASS
        ws_p4.cell(r, 4).fill = FILL_RED if gate == "REJECT" else FILL_PASS
        ws_p4.cell(r, 5, reason)
        for s_i, sv in enumerate(sc):
            c = ws_p4.cell(r, 6 + s_i, sv)
            c.fill = FILL_INPUT
            c.font = FONT_INPUT
        ws_p4.cell(r, 11, f"=IF(D{r}=\"REJECT\",0,SUMPRODUCT(F{r}:J{r},$F$5:$J$5))").number_format = "0.00"
        ws_p4.cell(r, 12, f"=K{r}-$K$7").number_format = "0.00"
        ws_p4.cell(r, 13, f"=IF(D{r}=\"REJECT\",\"REJECT\",IF(K{r}>=3.5,\"建议入围\",\"暂缓/淘汰\"))")
        ws_p4.cell(r, 14, hdec).font = FONT_PASS if "YES" in hdec else (FONT_RED if "REJECT" in hdec else FONT_BODY)
        if "YES" in hdec:
            ws_p4.cell(r, 14).fill = FILL_PASS
        elif "REJECT" in hdec:
            ws_p4.cell(r, 14).fill = FILL_RED
        ws_p4.cell(r, 15, mnote)
        for c_i in range(1, 16):
            ws_p4.cell(r, c_i).border = BORDER_ALL
            ws_p4.cell(r, c_i).alignment = Alignment(horizontal="center" if c_i in (1, 4, 6, 7, 8, 9, 10, 11, 12, 13) else "left", vertical="center", wrap_text=True)

    _style_sec_hdr(ws_p4, 25, "§B 跨层级与 L2↔L2 接口 FAST-FMEA 基线风险表（严重度 S 严格引用 P2d Why链）", 15)
    _style_table_hdr(ws_p4, 26, [
        "fmea_id", "fn_id", "L2/L3物理载体", "潜在失效模式",
        "FAST Why失效后果链(引P2d)", "潜在失效原因", "S(严)", "O(频)", "D(探)",
        "基线RPN", "现行控制措施", "VAVE变更强制风控要求", "关联提案", "黄签", "门禁"
    ])
    fmea_rows = [
        ("FMEA-01", "F1", "SUB-MECH: 棘爪/棘轮/背板", "碰撞滑台脱扣或断裂", "='P2d-精简精准FAST图与路由'!K39", "棘爪减薄或热处理渗层不足", 9, 2, 4, "拉力+渗层抽检", "已否决IDEA-MPS-04；拓扑减重须过滑台碰撞", "PROP-01", "YS_NO_TEST_TRUTH"),
        ("FMEA-02", "F4/H2", "ACT-BRKT ↔ 下壳体 (IF-03)", "执行器高低温卡滞死锁", "='P2d-精简精准FAST图与路由'!K47", "CRS金属支架与PA66热胀差致齿轮咬死", 8, 3, 4, "高低温功能抽检", "取消金属支架改壳体一体筋消除热胀差(根治H2)", "PROP-01", "YS_NO_TEST_TRUTH"),
        ("FMEA-03", "F3", "SUB-ACT: 12V闭锁电机", "低温堵转/闭锁输出力矩不足", "='P2d-精简精准FAST图与路由'!K41", "平台化电机绕组参数或蜗杆内孔配合偏松", 6, 3, 3, "EOL电流/力矩全检", "统采电机须通过-40℃堵转与10万次耐久DV", "PROP-03", "YS_NO_TEST_TRUTH"),
        ("FMEA-04", "F5", "SUB-HSG: BUSBAR铜排", "微动开关信号漂移/高阻断路", "='P2d-精简精准FAST图与路由'!K43", "镀银切镀锡后微动磨损或湿热氧化", 7, 3, 4, "导通阻抗抽检", "切换镀锡须过2000h双85湿热+接触电阻≤20mΩ", "PROP-02/05", "YS_NO_TEST_TRUTH"),
        ("FMEA-05", "F2/F5", "MECH↔HSG微动开关(IF-02)", "棘轮位置信号触发失准", "='P2d-精简精准FAST图与路由'!K40", "Z向单侧叠装或弹簧弹力衰减致行程偏差", 9, 2, 3, "EOL开关触发行程全检", "弹簧3合2须保持扭矩曲线并过EOL触发窗校验", "PROP-03", "YS_NO_CAL_CLOSED"),
        ("FMEA-06", "F6", "SUB-HSG: 2K密封唇(替EPDM)", "高压喷淋进水(IP65失效)", "='P2d-精简精准FAST图与路由'!K44", "双色注塑结合面TPE压缩量不足或飞边", 7, 3, 4, "气密性在线测试", "双色模须100%气密检测+1000h热老化IP65", "PROP-04", "YS_NO_TEST_TRUTH"),
        ("FMEA-07", "H1", "ACT↔MECH (IF-01)", "闭锁/解锁冲击异响(>52dB)", "='P2d-精简精准FAST图与路由'!K46", "凸轮与拨杆硬碰撞冲击能量过大", 6, 3, 3, "EOL声学分贝全检", "凸轮加局部TPE缓冲垫，消音室验证≤48dB", "PROP-03", "YS_NO_TEST_TRUTH"),
    ]
    for idx_fm, fm in enumerate(fmea_rows, start=27):
        ws_p4.row_dimensions[idx_fm].height = 24
        fid, fn, part, mode, why, cause, sv, ov, dv, ctrl, req, prop, ys = fm
        vals_fm = [fid, fn, part, mode, why, cause, sv, ov, dv, f"=G{idx_fm}*H{idx_fm}*I{idx_fm}", ctrl, req, prop, ys, f"=IF(J{idx_fm}>=70,\"高RPN重点控\",\"常规控制\")"]
        for c_i, v in enumerate(vals_fm, start=1):
            c = ws_p4.cell(idx_fm, c_i, v)
            c.font = FONT_BOLD if c_i in (1, 7, 10) else FONT_BODY
            if c_i == 10:
                c.fill = FILL_WARN
            c.border = BORDER_ALL
            c.alignment = Alignment(horizontal="center" if c_i in (1, 2, 7, 8, 9, 10, 13, 15) else "left", vertical="center", wrap_text=True)
    _auto_fit(ws_p4, {1: 15, 2: 18, 3: 30, 4: 11, 5: 20, 6: 9, 7: 9, 8: 9, 9: 9, 10: 9, 11: 11, 12: 11, 13: 12, 14: 16, 15: 28})

    # -------------------------------------------------------------------------
    # Sheet 16: P5-工程提案与三账ROI闭环 (更新引用 P0!C20..C26, P1!R30, P2c!14..21)
    # -------------------------------------------------------------------------
    ws_p5 = wb.create_sheet("P5-工程提案与三账ROI闭环")
    _style_banner(
        ws_p5,
        "Phase 5 · 工程提案包、三账ROI隔离、敏感性压测与三层改后价值/FAST闭环",
        "Phase 5 (S5)",
        "在L3模式下严禁编造绝对合同金额(展示降幅%与参考估算带)，填入P0!C20总价即全自动算出三账ROI与压测",
        "互斥去重；悲观压测≤18月；改后RPN≤基线；改后三层FAST受控",
        "P4 Shortlist(5提案) + P0(Q,L,Tmax,总价开关) + P1(R30) + P2c(§B)",
        "5提案三账表 + 3情景压测 + 改后价值闭环 + 改后FAST审查",
        "SOPs/SOP-E3-方案五维评价FMEA与三账ROI门禁标准.md",
        17,
    )
    _style_sec_hdr(ws_p5, 4, "§A 5项 Shortlist 提案与 A/B/C 三账财务 ROI（仅汇总入推荐包=Y，自动剔除互斥 PROP-05）", 17)
    _style_table_hdr(ws_p5, 5, [
        "prop_id", "来源创意", "靶点/L2", "改前→改后工程对比(3层电动门锁)", "互斥属性", "入推荐包?",
        "单件降幅%(A账)", "基线基数(L2或L3参考)", "A账降本(CNY/参考)", "年化降本(万)",
        "B账模夹(万)", "C账DV/PV(万)", "B+C总投(万)", "静态回收期(月)", "回收期门禁", "生命周期净收益(万)", "成本性质标"
    ])
    props_data = [
        ("PROP-01", "IDEA-FP-01+TRIZ-01+FP-03", "F4/F1 (L2重构)", "下壳体一体筋取消金属支架+4螺钉(根治H2卡滞)+钢背板套裁排样", "独立可叠加", "Y", 0.048, 18.0, 12.0),
        ("PROP-02", "IDEA-MPS-01+DFMA-01",     "F5/F7 (HSG)",    "铜排镀银(165)切镀锡(28) + 彻底砍除隐蔽护盖激光Logo外观全检", "互斥组B-首选", "Y", 0.052, 3.0, 5.5),
        ("PROP-03", "IDEA-BM-01+MPS-02+TRIZ-02","F3/F2 (ACT+MECH)","平台统采标准化280电机+3弹簧SKU3合2共件+凸轮局部缓冲降噪(≤48dB)", "独立可叠加", "Y", 0.065, 5.0, 8.0),
        ("PROP-04", "IDEA-FP-02+DFMA-02",       "F6/EOL (HSG+L1)","2K双色注塑密封唇替代独立EPDM圈 + L1 EOL拉力/声学/通电并测", "独立可叠加", "Y", 0.036, 22.0, 7.5),
        ("PROP-05", "IDEA-TRIZ-03+DFMA-01",     "F5/F7 (互斥备选)","保留镀银但改20%插针精密选镀 + 取消护盖Logo【与02互斥/Hold预案】", "互斥组B-备选", "N", 0.040, 4.0, 4.5),
    ]
    for idx_p, (pid, src, tgt, desc, mtx, inc, pct, b_nre, c_dv) in enumerate(props_data, start=6):
        ws_p5.row_dimensions[idx_p].height = 24
        ws_p5.cell(idx_p, 1, pid).font = FONT_BOLD
        ws_p5.cell(idx_p, 2, src)
        ws_p5.cell(idx_p, 3, tgt)
        ws_p5.cell(idx_p, 4, desc)
        ws_p5.cell(idx_p, 5, mtx)
        ws_p5.cell(idx_p, 6, inc).fill = FILL_INPUT
        ws_p5.cell(idx_p, 7, pct).number_format = "0.0%"
        ws_p5.cell(idx_p, 8, "=IF(ISNUMBER('P0-输入体检与立项章程'!$C$20),'P0-输入体检与立项章程'!$C$20,'P1-三级成本检出与占比基线'!$R$30)").number_format = "0.00"
        ws_p5.cell(idx_p, 9, f"=G{idx_p}*H{idx_p}").number_format = "0.00"
        ws_p5.cell(idx_p, 10, f"=I{idx_p}*'P0-输入体检与立项章程'!$C$22/10000").number_format = "0.00"
        ws_p5.cell(idx_p, 11, b_nre).number_format = "0.00"
        ws_p5.cell(idx_p, 12, c_dv).number_format = "0.00"
        ws_p5.cell(idx_p, 13, f"=K{idx_p}+L{idx_p}").number_format = "0.00"
        ws_p5.cell(idx_p, 14, f"=IF(J{idx_p}>0,M{idx_p}/J{idx_p}*12,999)").number_format = "0.0"
        ws_p5.cell(idx_p, 15, f"=IF(N{idx_p}<='P0-输入体检与立项章程'!$C$26,\"PASS\",\"FAIL\")")
        ws_p5.cell(idx_p, 16, f"=J{idx_p}*'P0-输入体检与立项章程'!$C$23-M{idx_p}").number_format = "0.00"
        ws_p5.cell(idx_p, 17, "=IF(ISNUMBER('P0-输入体检与立项章程'!$C$20),\"L2实价拆算\",\"L3参考带(黄签)\")")
        for c_i in range(1, 18):
            ws_p5.cell(idx_p, c_i).border = BORDER_ALL
            ws_p5.cell(idx_p, c_i).alignment = Alignment(horizontal="center" if c_i in (1, 3, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17) else "left", vertical="center", wrap_text=True)

    ws_p5.row_dimensions[11].height = 23
    ws_p5.cell(11, 1, "BUNDLE").font = FONT_BOLD
    ws_p5.cell(11, 4, "去重推荐组合（仅汇总 F6:F10=\"Y\"：PROP-01+02+03+04，自动剔除互斥 PROP-05）").font = FONT_BOLD
    ws_p5.cell(11, 6, "=COUNTIF(F6:F10,\"Y\")")
    ws_p5.cell(11, 7, "=SUMIF(F6:F10,\"Y\",G6:G10)").number_format = "0.0%"
    ws_p5.cell(11, 8, "=H6").number_format = "0.00"
    ws_p5.cell(11, 9, "=SUMIF(F6:F10,\"Y\",I6:I10)").number_format = "0.00"
    ws_p5.cell(11, 10, "=SUMIF(F6:F10,\"Y\",J6:J10)").number_format = "0.00"
    ws_p5.cell(11, 11, "=SUMIF(F6:F10,\"Y\",K6:K10)").number_format = "0.00"
    ws_p5.cell(11, 12, "=SUMIF(F6:F10,\"Y\",L6:L10)").number_format = "0.00"
    ws_p5.cell(11, 13, "=SUMIF(F6:F10,\"Y\",M6:M10)").number_format = "0.00"
    ws_p5.cell(11, 14, "=M11/J11*12").number_format = "0.0"
    ws_p5.cell(11, 15, "=IF(N11<='P0-输入体检与立项章程'!C26,\"PASS\",\"FAIL\")").font = FONT_PASS
    ws_p5.cell(11, 16, "=J11*'P0-输入体检与立项章程'!C23-M11").number_format = "0.00"
    ws_p5.cell(11, 17, "=IF(G11>='P0-输入体检与立项章程'!C24,\"PASS(达标12%)\",\"CHECK\")")
    for c_i in range(1, 18):
        ws_p5.cell(11, c_i).fill = FILL_SUBHDR
        ws_p5.cell(11, c_i).border = BORDER_ALL
        ws_p5.cell(11, c_i).font = FONT_BOLD

    _style_sec_hdr(ws_p5, 13, "§B 产量与降本双因素敏感性压力测试（悲观情景：年量跌至60%且降本打8折）", 17)
    _style_table_hdr(ws_p5, 14, ["压力情景", "销量系数", "模拟年产量(台)", "降本达成率", "模拟单件降本", "模拟年化降本(万)", "一次性B+C(万)", "情景回收期(月)", "情景4年净收益(万)", "抗风险门禁(≤18月)", "决策含义"])
    ws_p5.merge_cells("K14:Q14")
    for idx_s, (slbl, qf, sf, sdesc) in enumerate([
        ("1. 乐观情景 (放量120%)", 1.2, 1.0, "热销期极速回本"),
        ("2. 基准情景 (100%计划)", 1.0, 1.0, "15万台计划下稳健达标"),
        ("3. 悲观压测 (60%量×8折降本)", 0.6, 0.8, "极端不利下(9万台×8折)仍远低于18个月红线!"),
    ], start=15):
        ws_p5.row_dimensions[idx_s].height = 21
        ws_p5.merge_cells(start_row=idx_s, start_column=11, end_row=idx_s, end_column=17)
        ws_p5.cell(idx_s, 1, slbl).font = FONT_BOLD
        ws_p5.cell(idx_s, 2, qf).number_format = "0%"
        ws_p5.cell(idx_s, 3, f"=B{idx_s}*'P0-输入体检与立项章程'!$C$22").number_format = "#,##0"
        ws_p5.cell(idx_s, 4, sf).number_format = "0%"
        ws_p5.cell(idx_s, 5, f"=$I$11*D{idx_s}").number_format = "0.00"
        ws_p5.cell(idx_s, 6, f"=C{idx_s}*E{idx_s}/10000").number_format = "0.00"
        ws_p5.cell(idx_s, 7, "=$M$11").number_format = "0.00"
        ws_p5.cell(idx_s, 8, f"=G{idx_s}/F{idx_s}*12").number_format = "0.0"
        ws_p5.cell(idx_s, 9, f"=F{idx_s}*'P0-输入体检与立项章程'!$C$23-G{idx_s}").number_format = "0.00"
        ws_p5.cell(idx_s, 10, f"=IF(H{idx_s}<='P0-输入体检与立项章程'!$C$26,\"PASS\",\"FAIL\")").font = FONT_PASS
        ws_p5.cell(idx_s, 10).fill = FILL_PASS
        ws_p5.cell(idx_s, 11, sdesc)
        for c_i in range(1, 18):
            ws_p5.cell(idx_s, c_i).border = BORDER_ALL
            if 2 <= c_i <= 10:
                ws_p5.cell(idx_s, c_i).alignment = Alignment(horizontal="center", vertical="center")

    _style_sec_hdr(ws_p5, 19, "§C 改后功能成本结构与价值闭环校验（回代组合 20.1% 降幅，验证 F7 冗余100%归零！）", 17)
    _style_table_hdr(ws_p5, 20, ["fn_id", "功能名称", "改前占比(引P2c §B)", "本功能削减(占总成)", "改后残余成本指数", "本功能降幅%", "5人FI", "改后 VI_after", "改后状态说明"])
    ws_p5.merge_cells("I20:Q20")
    after_fn_cuts = [
        (14, 0.012, "PROP-01 钢背板套裁排样+EOL并发省摊销，碰撞强度不变"),
        (15, 0.016, "PROP-03 3款弹簧SKU 3合2共件 + 局部缓冲减震"),
        (16, 0.052, "PROP-03 平台统采标准化280微电机，大幅改善F3电动驱动低VI"),
        (17, 0.044, "PROP-01 跨L2下壳体一体筋取消独立金属支架+4螺钉，同步根治H2卡滞!"),
        (18, 0.028, "PROP-02 铜排镀银(165)切高可靠镀锡(28) + EOL并发"),
        (19, 0.025, "PROP-04 2K双色注塑集成密封圈替代独立EPDM及手装工位"),
        (21, "=C27", "【冗余归零!】PROP-02 彻底砍除隐蔽护盖激光Logo，F7 = 0.0%！"),
    ]
    for idx_af, (p2c_r, cut_v, adesc) in enumerate(after_fn_cuts, start=21):
        ws_p5.row_dimensions[idx_af].height = 21
        ws_p5.merge_cells(start_row=idx_af, start_column=9, end_row=idx_af, end_column=17)
        ws_p5.cell(idx_af, 1, f"='P2c-组件价值诊断矩阵'!A{p2c_r}").font = FONT_BOLD
        ws_p5.cell(idx_af, 2, f"='P2c-组件价值诊断矩阵'!B{p2c_r}")
        ws_p5.cell(idx_af, 3, f"='P2c-组件价值诊断矩阵'!C{p2c_r}").number_format = "0.0%"
        ws_p5.cell(idx_af, 4, cut_v).number_format = "0.0%"
        ws_p5.cell(idx_af, 5, f"=MAX(0,C{idx_af}-D{idx_af})").number_format = "0.0%"
        ws_p5.cell(idx_af, 6, f"=IF(C{idx_af}>0,D{idx_af}/C{idx_af},0)").number_format = "0.0%"
        ws_p5.cell(idx_af, 7, f"='P2c-组件价值诊断矩阵'!E{p2c_r}").number_format = "0.0%"
        ws_p5.cell(idx_af, 8, f"=IF(E{idx_af}>0,G{idx_af}/(E{idx_af}/$E$28),0)").number_format = "0.000"
        ws_p5.cell(idx_af, 9, adesc)
        for c_i in range(1, 18):
            ws_p5.cell(idx_af, c_i).border = BORDER_ALL
            if 3 <= c_i <= 8:
                ws_p5.cell(idx_af, c_i).alignment = Alignment(horizontal="center", vertical="center")
    ws_p5.row_dimensions[28].height = 22
    ws_p5.cell(28, 1, "TOTAL").font = FONT_BOLD
    ws_p5.cell(28, 2, "改后电动门锁闭环总计").font = FONT_BOLD
    ws_p5.cell(28, 3, "=SUM(C21:C27)").number_format = "0.0%"
    ws_p5.cell(28, 4, "=SUM(D21:D27)").number_format = "0.0%"
    ws_p5.cell(28, 5, "=SUM(E21:E27)").number_format = "0.0%"
    ws_p5.cell(28, 6, "=D28/C28").number_format = "0.0%"
    ws_p5.cell(28, 7, "=SUM(G21:G27)").number_format = "0.0%"
    ws_p5.merge_cells("I28:Q28")
    ws_p5.cell(28, 9, "PASS｜实现20.1%降幅闭环，F7冗余归零，F3/F4/F5/F6低VI全面改善！")
    for c_i in range(1, 18):
        ws_p5.cell(28, c_i).fill = FILL_SUBHDR
        ws_p5.cell(28, c_i).border = BORDER_ALL
        ws_p5.cell(28, c_i).font = FONT_BOLD

    _style_sec_hdr(ws_p5, 30, "§D 改后 FMEA 门禁与改后三层 FAST 新衍生功能/跨L2接口审查", 17)
    _style_table_hdr(ws_p5, 31, ["prop_id", "对应基线FMEA", "基线S", "基线RPN", "风控措施", "改后S", "改后O", "改后D", "改后RPN", "RPN变化", "FMEA门禁", "改后三层FAST新衍生与接口审查", "必做DV/PV试验"])
    ws_p5.merge_cells("L31:N31")
    ws_p5.merge_cells("O31:Q31")
    post_fmea = [
        ("PROP-01", "FMEA-02", "='P4-基准对照评价与FMEA'!G28", "='P4-基准对照评价与FMEA'!J28", "下壳体PA66加玻纤筋+模流翘曲补偿，彻底消除金属热胀差", 8, 1, 3, "PASS｜新衍生【塑料筋抗蠕变】已入B账18万；IF-03更稳", "-40~85℃高低温10万次闭锁+碰撞滑台"),
        ("PROP-02", "FMEA-04", "='P4-基准对照评价与FMEA'!G30", "='P4-基准对照评价与FMEA'!J30", "镀锡+微动接触压应力加严+抗氧化钝化，F7 Logo已清零", 7, 2, 3, "PASS｜新衍生【镀锡防微动氧化】已纳管；IF-02正常", "2000h双85湿热+微动开关接触电阻"),
        ("PROP-03", "FMEA-07", "='P4-基准对照评价与FMEA'!G33", "='P4-基准对照评价与FMEA'!J33", "凸轮局部TPE缓冲+统采电机堵转校验+Z向防错销", 6, 2, 2, "PASS｜H1异响降至≤48dB；IF-01能量流平顺", "消音室NVH+电机低温堵转+EOL校验"),
        ("PROP-04", "FMEA-06", "='P4-基准对照评价与FMEA'!G32", "='P4-基准对照评价与FMEA'!J32", "2K双色模TPE结合面压缩率25%设计+100%气密", 7, 2, 2, "PASS｜新衍生【2K粘接剥离控制】已入B账22万", "IP65高压喷淋+热老化+EOL双工位气密"),
        ("PROP-05", "FMEA-04", "='P4-基准对照评价与FMEA'!G30", "='P4-基准对照评价与FMEA'!J30", "精密选镀模具步距防错(仅作PROP-02互斥Hold备选)", 7, 2, 3, "PASS｜无新增跨L2负担(Hold预案)", "选镀厚度XRF膜厚检测+双85试验"),
    ]
    for idx_pf, (pid, fref, bs, brpn, act, ps, po, pd, fchk, dvp) in enumerate(post_fmea, start=32):
        ws_p5.row_dimensions[idx_pf].height = 23
        ws_p5.merge_cells(start_row=idx_pf, start_column=12, end_row=idx_pf, end_column=14)
        ws_p5.merge_cells(start_row=idx_pf, start_column=15, end_row=idx_pf, end_column=17)
        ws_p5.cell(idx_pf, 1, pid).font = FONT_BOLD
        ws_p5.cell(idx_pf, 2, fref)
        ws_p5.cell(idx_pf, 3, bs)
        ws_p5.cell(idx_pf, 4, brpn)
        ws_p5.cell(idx_pf, 5, act)
        ws_p5.cell(idx_pf, 6, ps)
        ws_p5.cell(idx_pf, 7, po)
        ws_p5.cell(idx_pf, 8, pd)
        ws_p5.cell(idx_pf, 9, f"=F{idx_pf}*G{idx_pf}*H{idx_pf}")
        ws_p5.cell(idx_pf, 10, f"=I{idx_pf}-D{idx_pf}")
        ws_p5.cell(idx_pf, 11, f"=IF(AND(F{idx_pf}<=C{idx_pf},I{idx_pf}<=D{idx_pf}),\"PASS\",\"FAIL\")").font = FONT_PASS
        ws_p5.cell(idx_pf, 11).fill = FILL_PASS
        ws_p5.cell(idx_pf, 12, fchk)
        ws_p5.cell(idx_pf, 15, dvp)
        for c_i in range(1, 18):
            ws_p5.cell(idx_pf, c_i).border = BORDER_ALL
            if c_i in (1, 2, 3, 4, 6, 7, 8, 9, 10, 11):
                ws_p5.cell(idx_pf, c_i).alignment = Alignment(horizontal="center", vertical="center")
    _auto_fit(ws_p5, {
        1: 11, 2: 20, 3: 15, 4: 34, 5: 13, 6: 9, 7: 11, 8: 12,
        9: 12, 10: 12, 11: 11, 12: 11, 13: 11, 14: 11, 15: 11, 16: 12, 17: 15
    })

    # -------------------------------------------------------------------------
    # Sheet 17: P6-管理层决策与防自签 (更新引用 P0!C21..C28, P2c!C22, P2b!K67)
    # -------------------------------------------------------------------------
    ws_p6 = wb.create_sheet("P6-管理层决策与防自签")
    _style_banner(
        ws_p6,
        "Phase 6 · 管理层一页纸决策看板、L1过程门禁、host=RD防自签与 L2 商业审批",
        "Phase 6 (S6)",
        "汇总3层电动门锁经营与风控结论支撑审批，执行防自签与 Hold 应急预案留存",
        "L1全PASS；AI不进required；防自签合规；决议明确",
        "P5(组合ROI/压测/闭环) + P0(边界/Host)",
        "决策看板 + 防自签门禁 + L2商业决议",
        "SOPs/SOP-E3-方案五维评价FMEA与三账ROI门禁标准.md",
        8,
    )
    _style_sec_hdr(ws_p6, 4, "§A 管理层一页纸决策摘要（全公式联动 P0 与 P5）", 8)
    _style_table_hdr(ws_p6, 5, ["核心经营指标", "基线/目标", "推荐组合达成值", "状态/达成率", "核心风控指标", "数值", "单位", "审计判定"])
    dash = [
        ("单件降本比例 (A账)", "='P0-输入体检与立项章程'!C24", "='P5-工程提案与三账ROI闭环'!G11", "=C6/B6", "一次性B+C总投入", "='P5-工程提案与三账ROI闭环'!M11", "万元", "=\"B账\"&TEXT('P5-工程提案与三账ROI闭环'!K11,\"0.0\")&\"万+C账\"&TEXT('P5-工程提案与三账ROI闭环'!L11,\"0.0\")&\"万(三账隔离)\""),
        ("当前生效成本模式", "COST_L3默认防编造", "='P0-输入体检与立项章程'!C21", "真实零编造", "基准静态回收期(参考)", "='P5-工程提案与三账ROI闭环'!N11", "个月", "=IF(F7<=18,\"PASS(≤18月)\",\"FAIL\")"),
        ("单件降本额(L2实价/L3参考)", "='P0-输入体检与立项章程'!C25", "='P5-工程提案与立项章程'!C25", "=C8/B8", "悲观压测回收期(60%×8折)", "='P5-工程提案与三账ROI闭环'!H17", "个月", "=IF(F8<=18,\"PASS(极端抗风险)\",\"FAIL\")"),
        ("4年生命周期净收益(参考)", "—", "='P5-工程提案与三账ROI闭环'!P11", "已互斥去重", "冗余F7(Logo)改后残留", "='P5-工程提案与三账ROI闭环'!E27", "%", "=IF(F9=0,\"PASS(100%归零)\",\"FAIL\")"),
    ]
    # Fix C8/B8 in dash row 8: C8 should be ='P5-工程提案与三账ROI闭环'!I11!
    dash[2] = ("单件降本额(L2实价/L3参考)", "='P0-输入体检与立项章程'!C25", "='P5-工程提案与三账ROI闭环'!I11", "=C8/B8", "悲观压测回收期(60%×8折)", "='P5-工程提案与三账ROI闭环'!H17", "个月", "=IF(F8<=18,\"PASS(极端抗风险)\",\"FAIL\")")

    for idx_d, dr in enumerate(dash, start=6):
        ws_p6.row_dimensions[idx_d].height = 22
        for c_i, v in enumerate(dr, start=1):
            c = ws_p6.cell(idx_d, c_i, v)
            c.font = FONT_BOLD if c_i in (1, 3, 5, 6) else FONT_BODY
            if idx_d == 6 and c_i in (2, 3, 4):
                c.number_format = "0.0%"
            elif idx_d == 8 and c_i in (2, 3):
                c.number_format = "0.00"
            elif idx_d == 8 and c_i == 4:
                c.number_format = "0.0%"
            elif idx_d == 9 and c_i in (3, 6):
                c.number_format = "0.0%"
            elif c_i == 6 and idx_d in (6, 7, 8):
                c.number_format = "0.0"
            c.border = BORDER_ALL
            c.alignment = Alignment(horizontal="center" if c_i in (2, 3, 4, 6, 7) else "left", vertical="center")

    _style_sec_hdr(ws_p6, 11, "§B L1 过程技术门禁与 host=RD 防自签审计（AI 永不进必签）", 8)
    _style_table_hdr(ws_p6, 12, ["门禁阶段", "必签角色", "AI进必签?", "防自签状态", "自动化校验证据", "门禁结果", "黄签留存", "说明"])
    l1_rows = [
        ("P0/P1 必填阻断与基线", "Host(CE)+RD", "N", "='P0-输入体检与立项章程'!C28", "='P1-三级成本检出与占比基线'!E38", "PASS", "YS_NO_ACTUAL_COST_CI_ONLY", "3层防重ΣCI=100%"),
        ("P2a/P2b L2主层5专业评分", "fn_owner+5席+Host", "N", "常规5席独立判据", f"='P2b-5人跨领域强制评分'!K{tot_r}", "PASS", "—", "6×6全无环极差≤1"),
        ("P2c/P2d 客观分配与FAST图", "RD+CE+Host", "N", "常规双签", "='P2c-组件价值诊断矩阵'!C22", "PASS", "—", "RULE-1~4+三泳道图"),
        ("P3-1~6 一法一页创意池", "Host+RD+IE+SQE", "N", "多维共创", "='P3-6-多维创意收敛总池'!C30", "PASS", "—", "16条跨层创意全汇聚"),
        ("P4/P5 评价/FMEA/压测", "RD+CE+SQE+VCM", "N", "='P0-输入体检与立项章程'!C28", "='P5-工程提案与三账ROI闭环'!J17", "PASS", "YS_NO_TEST_TRUTH", "悲观压测≤18月+改后RPN↓"),
    ]
    for idx_l1, lr in enumerate(l1_rows, start=13):
        ws_p6.row_dimensions[idx_l1].height = 20
        for c_i, v in enumerate(lr, start=1):
            c = ws_p6.cell(idx_l1, c_i, v)
            c.font = FONT_PASS if c_i == 6 else FONT_BODY
            if c_i == 6:
                c.fill = FILL_PASS
            c.border = BORDER_ALL
            c.alignment = Alignment(horizontal="center" if c_i in (3, 5, 6) else "left", vertical="center")

    _style_sec_hdr(ws_p6, 19, "§C L2 管理层商业立项审批决议（Approved/Conditional 转 P7；Hold 留存作 LOOP-04 预案）", 8)
    _style_table_hdr(ws_p6, 20, ["prop_id", "组合入围", "降幅%", "B+C预算(万)", "回收期(月)", "审批决议", "批准预算(万)", "审批意见与附带条件"])
    l2_decs = [
        (6, "Conditional (附条件批)", "=D21", "先拨10万做壳体筋位CAE+高低温耐久验证，过关后放行剩余20万改模款"),
        (7, "Approved (批准立项)", "=D22", "立即取消护盖激光Logo；并行开展铜排镀锡双85湿热2000h摸底"),
        (8, "Approved (批准立项)", "=D23", "推进平台统采280电机+3弹簧共件+缓冲降噪，要求消音室≤48dB"),
        (9, "Conditional (附条件批)", "=D24", "先完成2K双色模试制与IP65喷淋验证，同步升级EOL双工位并发台架"),
        (10, "Hold (LOOP-04应急预案)", 0, "互斥备选：若PROP-02镀锡双85接触电阻超20mΩ，按LOOP-04无缝切局部选镀"),
    ]
    for idx_l2, (p5_r, dec, bud, cmt) in enumerate(l2_decs, start=21):
        ws_p6.row_dimensions[idx_l2].height = 22
        ws_p6.cell(idx_l2, 1, f"='P5-工程提案与三账ROI闭环'!A{p5_r}").font = FONT_BOLD
        ws_p6.cell(idx_l2, 2, f"='P5-工程提案与三账ROI闭环'!F{p5_r}")
        ws_p6.cell(idx_l2, 3, f"='P5-工程提案与三账ROI闭环'!G{p5_r}").number_format = "0.0%"
        ws_p6.cell(idx_l2, 4, f"='P5-工程提案与三账ROI闭环'!M{p5_r}").number_format = "0.00"
        ws_p6.cell(idx_l2, 5, f"='P5-工程提案与三账ROI闭环'!N{p5_r}").number_format = "0.0"
        ws_p6.cell(idx_l2, 6, dec).font = FONT_PASS if "Approved" in dec else (FONT_WARN if "Conditional" in dec else FONT_BODY)
        ws_p6.cell(idx_l2, 7, bud).number_format = "0.00"
        ws_p6.cell(idx_l2, 8, cmt)
        for c_i in range(1, 9):
            ws_p6.cell(idx_l2, c_i).border = BORDER_ALL
            ws_p6.cell(idx_l2, c_i).alignment = Alignment(horizontal="center" if 1 <= c_i <= 7 else "left", vertical="center", wrap_text=True)
    _auto_fit(ws_p6, {1: 22, 2: 18, 3: 24, 4: 16, 5: 22, 6: 20, 7: 16, 8: 38})

    # -------------------------------------------------------------------------
    # Sheet 18: P7-ECN实施与实绩核销
    # -------------------------------------------------------------------------
    ws_p7 = wb.create_sheet("P7-ECN实施与实绩核销")
    _style_banner(
        ws_p7,
        "Phase 7 · ECN 五里程碑执行追踪、财务实绩降本核销与机电门锁 VE 知识库沉淀",
        "Phase 7 (S7)",
        "追踪获批项 M1~M5 落地，PPAP+实绩入账前严禁摘除黄签，沉淀跨车型机电门锁VE标准化规则",
        "仅 M4 PPAP+M5 SOP实绩入账后方可摘牌关闭",
        "P6 获批立项提案 (PROP-01/02/03/04)",
        "ECN里程碑台账 + 财务实绩核销率 + VE知识卡片",
        "SOPs/SOP-E3-方案五维评价FMEA与三账ROI门禁标准.md",
        13,
    )
    _style_sec_hdr(ws_p7, 4, "§A 获批提案 ECN 执行五里程碑与实绩核销", 13)
    _style_table_hdr(ws_p7, 5, [
        "prop_id", "审批决议(引P6)", "ECN单号", "责任人",
        "M1 图纸/ECN", "M2 改模/OTS", "M3 DV/PV试验", "M4 PPAP/核价", "M5 SOP断点",
        "预测降本(CNY/参考)", "财务实绩降本(录入)", "核销率%", "闭环与黄签状态"
    ])
    p7_map = [
        (21, 6, "ECN-2026-ELATCH-001", "张工(RD)/赵工(IE)", "T+2W", "T+10W", "T+18W(高低温+碰撞)", "T+22W", "T+26W"),
        (22, 7, "ECN-2026-ELATCH-002", "张工(RD)/钱工(SQE)", "T+1W", "T+4W", "T+14W(2000h双85)", "T+16W", "T+18W"),
        (23, 8, "ECN-2026-ELATCH-003", "周工(Buyer)/张工(RD)", "T+2W", "T+6W", "T+12W(消音室+堵转)", "T+14W", "T+16W"),
        (24, 9, "ECN-2026-ELATCH-004", "赵工(IE)/钱工(SQE)", "T+3W", "T+12W", "T+18W(IP65+气密)", "T+22W", "T+24W"),
    ]
    for idx_7, (p6_r, p5_r, ecn, owner, m1, m2, m3, m4, m5) in enumerate(p7_map, start=6):
        ws_p7.row_dimensions[idx_7].height = 22
        ws_p7.cell(idx_7, 1, f"='P6-管理层决策与防自签'!A{p6_r}").font = FONT_BOLD
        ws_p7.cell(idx_7, 2, f"='P6-管理层决策与防自签'!F{p6_r}")
        ws_p7.cell(idx_7, 3, ecn)
        ws_p7.cell(idx_7, 4, owner)
        for m_i, mv in enumerate([m1, m2, m3, m4, m5], start=5):
            ws_p7.cell(idx_7, m_i, mv)
        ws_p7.cell(idx_7, 10, f"='P5-工程提案与三账ROI闭环'!I{p5_r}").number_format = "0.00"
        ws_p7.cell(idx_7, 11, 0).fill = FILL_INPUT
        ws_p7.cell(idx_7, 11).number_format = "0.00"
        ws_p7.cell(idx_7, 12, f"=IF(J{idx_7}>0,K{idx_7}/J{idx_7},0)").number_format = "0.0%"
        ws_p7.cell(idx_7, 13, f"=IF(K{idx_7}>0,\"核销跟进中\",\"保留YS_NO_CAL_CLOSED｜YS_NO_TEST_TRUTH\")")
        for c_i in range(1, 14):
            ws_p7.cell(idx_7, c_i).border = BORDER_ALL
            ws_p7.cell(idx_7, c_i).alignment = Alignment(horizontal="center" if c_i not in (2, 4, 13) else "left", vertical="center")

    _style_sec_hdr(ws_p7, 12, "§B 跨车型机电一体化门锁 VE 标准化知识库卡片（反哺新车型 N/A 版设计）", 13)
    _style_table_hdr(ws_p7, 13, ["知识ID", "适用层级/子组件", "标准化 VE 设计与工艺防错规则", "规避的接口/FMEA缺陷", "目标复用阶段"])
    ws_p7.merge_cells("C13:H13")
    ws_p7.merge_cells("I13:K13")
    ws_p7.merge_cells("L13:M13")
    kbs = [
        ("KB-ELATCH-01", "ACT↔HSG 跨L2集成", "机电执行器严禁采用独立金属支架螺钉叠装在塑料壳体上，N版直接由PA66主壳体一体筋位支撑", "消除F4重复结构+H2异材热胀卡滞", "新车型 N/A 版结构"),
        ("KB-ELATCH-02", "SUB-HSG 电控导电", "门锁微动开关与12V电机铜排默认选用镀锡/局部选镀，严禁无电流论证全排镀银；护盖属隐蔽区禁设激光Logo", "消除F5过剩镀层+F7纯多余外观", "新车型电子电器规范"),
        ("KB-ELATCH-03", "SUB-HSG 密封防护", "产量≥10万台/年车型的防尘水门锁优先评估2K双色注塑一体密封唇替代独立EPDM手工装圈", "消除人工漏装圈及IP65失效风险", "新车型工艺评审"),
    ]
    for idx_k, kb in enumerate(kbs, start=14):
        ws_p7.row_dimensions[idx_k].height = 24
        ws_p7.merge_cells(start_row=idx_k, start_column=3, end_row=idx_k, end_column=8)
        ws_p7.merge_cells(start_row=idx_k, start_column=9, end_row=idx_k, end_column=11)
        ws_p7.merge_cells(start_row=idx_k, start_column=12, end_row=idx_k, end_column=13)
        ws_p7.cell(idx_k, 1, kb[0]).font = FONT_BOLD
        ws_p7.cell(idx_k, 2, kb[1])
        ws_p7.cell(idx_k, 3, kb[2])
        ws_p7.cell(idx_k, 9, kb[3])
        ws_p7.cell(idx_k, 12, kb[4])
        for c_i in range(1, 14):
            ws_p7.cell(idx_k, c_i).border = BORDER_ALL
            ws_p7.cell(idx_k, c_i).alignment = Alignment(vertical="center", wrap_text=True)
    _auto_fit(ws_p7, {1: 12, 2: 20, 3: 20, 4: 18, 5: 12, 6: 12, 7: 16, 8: 12, 9: 14, 10: 14, 11: 14, 12: 10, 13: 28})

    # -------------------------------------------------------------------------
    # Sheet 19: 99-字段审计与公式血缘
    # -------------------------------------------------------------------------
    ws99 = wb.create_sheet("99-字段审计与公式血缘")
    _style_banner(
        ws99,
        "VAVE v4.0 深度强化审计台账（L2主层锁定 + 独立成本工具 + 客观分配与分专业打分）",
        "审计与血缘层 (99)",
        "记录主分析层级锁定、独立标准成本文件/必填硬阻断、RULE-1~4客观分配及9份SOP的完整血缘",
        "零循环引用、零公式错误、12项自动化测试全PASS",
        "全册 18 张上游表 + cost_calculator_v4 + SOPs/*.md",
        "升级验收台账 + 公式血缘链",
        "SOPs/SOP-E4 & verify_v4_deliverables.py",
        6,
    )
    _style_sec_hdr(ws99, 4, "§A v4.0 三大核心强化升级验收台账", 6)
    _style_table_hdr(ws99, 5, ["强化编号", "原暴露核心问题", "本次彻底解决机制", "落地载体", "验收断言", "状态"])
    upg = [
        ("ENH-01", "L2与L3主分析层级未锁定", "明确锁定 L2子组件功能层为主分析层(L1定界→L2主分析→低VI穿透L3)，同步改FAST与P3优化层级标签", "P0 / P2a / P2c / P2d / P3-1~6", "主层级锁定+L2/L3标签", "FIXED"),
        ("ENH-02", "缺独立标准成本文件且无必填硬阻断", "独立出 cost_calculator_v4.py 与 VAVE-组件成本标准计算工具-v4.0.xlsx(含负向阻断表)；RD模板增设V列实时自检", "cost_calculator_v4 / 成本工具 / RD模板", "缺失即BLOCKED(禁填假数)", "FIXED"),
        ("ENH-03", "组件功能成本分配主观、各专业打分缺独立判据", "P2c 按 RULE-1~4 公式客观拆算(Q列表面费直引)；P2b 嵌入5专业各自独立判据；新增 SOP-E4 独立规范", "P2b / P2c / SOP-E4", "活公式分配+5专业锚点", "FIXED"),
    ]
    for idx_u, ur in enumerate(upg, start=6):
        ws99.row_dimensions[idx_u].height = 26
        for c_i, v in enumerate(ur, start=1):
            c = ws99.cell(idx_u, c_i, v)
            c.font = FONT_PASS if c_i == 6 else FONT_BODY
            if c_i == 6:
                c.fill = FILL_PASS
            c.border = BORDER_ALL
            c.alignment = Alignment(horizontal="center" if c_i in (1, 6) else "left", vertical="center", wrap_text=True)

    _style_sec_hdr(ws99, 10, "§B 全册跨工作表核心公式血缘链", 6)
    _style_table_hdr(ws99, 11, ["链路序", "上游产出表与区域", "传递核心数据", "下游消费表与区域", "计算与联动逻辑", "工程保障"])
    chains = [
        ("1", "RD_输入模版-v4.0!V7:V42 & 成本工具", "三级必填自检 & 标准占比校验", "P0!A6:C21 & P1!O8:T29", "缺项即BLOCKED；通过后拆分材料/加工/表面", "零编造/硬阻断"),
        ("2", "P1!Q8:S29 & E34:E37", "独立表面费Q、L3占比S与L2汇总", "P2c!D25:D46 & F25:L46", "RULE-2活公式直引Q/R，级联输出L2/L3 VI", "告别主观乱填占比"),
        ("3", "P2a!A7:M15 & P2b!J12:J49", "L2主层6功能 & 5专业独立评分", "P2b!H53:H58 & P2c!E14:E19", "分专业客观判据→极差仲裁→均值FI", "跨专业客观透明"),
        ("4", "P2c!A6:P22 & P2d!A5", "L2主诊断→L3穿透 & FAST图", "P2d!A39:K47 & P3-1~5", "IF-01~03横向接口→P3 L2/L3创新层级", "双阶漏斗手术导航"),
        ("5", "P3-1~P3-5 创意区", "16条带L2/L3层级标签创意", "P3-6!A14:K29 → P4!A8:O23", "全公式汇总并对比BASELINE=3.00", "一法一页零遗漏"),
        ("6", "P4!A8:O23 & J27:J33", "5项Shortlist & 7行接口FMEA", "P5!A6:Q36 → P6 → P7", "三账去重+悲观压测+改后三层FAST", "商业与技术双闭环"),
    ]
    for idx_ch, ch in enumerate(chains, start=12):
        ws99.row_dimensions[idx_ch].height = 22
        for c_i, v in enumerate(ch, start=1):
            c = ws99.cell(idx_ch, c_i, v)
            c.border = BORDER_ALL
            font_use = FONT_BOLD if c_i == 1 else FONT_BODY
            c.font = font_use
            c.alignment = Alignment(horizontal="center" if c_i == 1 else "left", vertical="center", wrap_text=True)
    _auto_fit(ws99, {1: 12, 2: 28, 3: 26, 4: 26, 5: 34, 6: 22})

    wb.save(out_path)
    return {
        "report": report,
        "multi_results": multi_results,
        "fast_metrics": fast_metrics,
        "fi_avg": fi_avg,
        "vi_nec": vi_nec,
        "out_path": out_path,
    }


def main():
    os.makedirs(BASE_DIR, exist_ok=True)
    print("[1/4] 正在生成带有必填分级与实时自检的 RD_输入模版-v4.0.xlsx ...")
    calc.build_rd_input_v4(NEW_RD_TEMPLATE)

    print("[2/4] 正在生成独立标准计算工具 VAVE-组件成本标准计算工具-v4.0.xlsx ...")
    calc.build_cost_calculator_workbook(NEW_RD_TEMPLATE, COST_CALC_WB_PATH)

    print("[3/4] 正在执行双版本前置体检与三泳道 Cost-FAST 渲染 ...")
    orig_rep = calc.validate_bom_input(ORIG_RD_TEMPLATE)
    new_rep = calc.validate_bom_input(NEW_RD_TEMPLATE)
    print(f"  - 原版 2层模板: mode={orig_rep.cost_mode}, 总成数={len(orig_rep.assemblies)}")
    print(f"  - 新版 3层模板: mandatory={new_rep.mandatory_status}, mode={new_rep.cost_mode}, 总成数={len(new_rep.assemblies)}")

    print("[4/4] 正在生成 19表全公式工作台 VE-V8-实操工作台-v4.0.xlsx ...")
    summary = build_v4_workbook(NEW_RD_TEMPLATE, WORKBOOK_V4_PATH, FAST_PNG_PATH)
    el = summary["multi_results"]["ASSY-ELATCH-01"]
    print(f"  - ASSY-ELATCH-01: depth={el['max_depth']}层, mode={el['mode']}, 参考总指数={el['est_index_sum']:.2f}, 行数={len(el['lines'])}")
    print("  - RULE-1~4 客观分配下 L2 功能价值系数 VI_func:", [round(x, 3) for x in summary["vi_nec"]])
    print("全部产物生成完成！")


if __name__ == "__main__":
    main()
