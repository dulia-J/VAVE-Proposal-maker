# -*- coding: utf-8 -*-
"""
根据 NHTSA DOT HS 811 666 官方拆解报告生成 3 份真实汽车零部件 BOM 测试用例 (.xlsx)。
严格复制 RD_输入模版-v4.0.xlsx 模板结构，零修改原始模板，未知字段如实留空。
"""

from __future__ import annotations

import os
import shutil
import openpyxl

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
TEMPLATE_XLSX = os.path.join(ROOT, "RD_输入模版-v4.0.xlsx")
OUT_DIR = os.path.dirname(os.path.abspath(__file__))

# 2010年美元兑人民币年均汇率 (Federal Reserve H.10 2010 avg)
FX_2010_CNY_PER_USD = 6.7695


def write_bom_workbook(
    out_path: str,
    rows: list[list],
    ctx_updates: dict[int, object],
) -> None:
    shutil.copy2(TEMPLATE_XLSX, out_path)
    wb = openpyxl.load_workbook(out_path)
    ws_bom = wb["RD-BOM输入表"]

    # Clear template rows 7..42 cols 1..21 while preserving col 22 (V) formula
    for r in range(7, ws_bom.max_row + 1):
        for c in range(1, 22):
            ws_bom.cell(r, c).value = None
        if r >= 7 + len(rows):
            ws_bom.cell(r, 22).value = None

    for idx, row_vals in enumerate(rows):
        r = 7 + idx
        for c_idx, val in enumerate(row_vals, start=1):
            ws_bom.cell(r, c_idx).value = val

    ws_ctx = wb["项目上下文与商业约束卡"]
    for row_idx, val in ctx_updates.items():
        ws_ctx.cell(row_idx, 2).value = val

    wb.save(out_path)


def main() -> None:
    # -------------------------------------------------------------------------
    # 用例 A：2011 Honda Accord 双叉臂前悬架核心结构总成（含 IBIS TCM 实价，COST_L1）
    # -------------------------------------------------------------------------
    case_a_rows = [
        [1, "前悬架", "—", "ASSY-ACCORD-FSUSP-01", "2011 Honda Accord 前悬架核心结构总成", 1, "总成工序", None, "assembly", None, None, None, None, 0, None, None, "无总成单独报价-见下级分件实价", "承受整车前轴载荷与转向操纵定位", "Y", "C-隐蔽不可见", "DOT HS 811 666 App.A p.458 + Sec.9.6.4.1 pp.392-394"],
        [2, "前悬架", "ASSY-ACCORD-FSUSP-01", "CMP-FSUSP-KFRAME-01", "前副车架 K-Frame (Engine Cradle)", 1, "自制件", "Steel", "stamping", 28.811, None, None, None, 0, None, round(81.80 * FX_2010_CNY_PER_USD, 2), "NHTSA DOT HS 811 666 Fig.431 p.392 ($81.80/veh * 6.7695)", "承载发动机与悬架安装基准", "Y", "C-隐蔽不可见", "质量28.811kg(p.458); 报告未公开单个K-frame板厚/面积/孔数故留空"],
        [2, "前悬架", "ASSY-ACCORD-FSUSP-01", "CMP-FSUSP-UCA-01", "前悬架上控制臂 (Upper Triangle)", 2, "自制件", "Steel", "stamping", 3.400, None, None, None, 0, None, round(3.40 * FX_2010_CNY_PER_USD, 2), "NHTSA DOT HS 811 666 Fig.432 p.393 ($6.80/2veh = $3.40/ea * 6.7695)", "控制前轮外倾角运动轨迹", "Y", "C-隐蔽不可见", "App.A总重6.800kg/2件=3.400kg/件; 未公开板厚/面积/孔数故留空"],
        [2, "前悬架", "ASSY-ACCORD-FSUSP-01", "CMP-FSUSP-LCA-01", "前悬架下控制臂 (Lower Triangle)", 2, "自制件", "Cast Iron", "casting", 7.100, None, None, None, 0, "防腐涂装", round(30.80 * FX_2010_CNY_PER_USD, 2), "NHTSA DOT HS 811 666 Fig.432 p.393 ($61.60/2veh = $30.80/ea * 6.7695)", "承受主要纵向与侧向地面冲击载荷", "Y", "C-隐蔽不可见", "App.A总重14.200kg/2件=7.100kg/件; p.393明示含机加工与防腐涂层"],
        [2, "前悬架", "ASSY-ACCORD-FSUSP-01", "CMP-FSUSP-KNUCKLE-01", "前悬架转向节 (Steering Knuckle)", 2, "自制件", "Cast Iron", "casting", 6.800, None, None, None, 0, None, round(34.60 * FX_2010_CNY_PER_USD, 2), "NHTSA DOT HS 811 666 Fig.433 p.394 ($69.20/2veh = $34.60/ea * 6.7695)", "连接车轮轴承、制动卡钳与转向拉杆", "Y", "C-隐蔽不可见", "App.A总重13.600kg/2件=6.800kg/件; 未公开表面积与具体涂装"],
        [2, "前悬架", "ASSY-ACCORD-FSUSP-01", "CMP-FSUSP-STAB-01", "前悬架稳定杆 (Stabilizer Bar)", 1, "自制件", "AHSS", "machining", 3.610, None, None, None, 0, None, round(7.70 * FX_2010_CNY_PER_USD, 2), "NHTSA DOT HS 811 666 Fig.434 p.394 ($7.70/veh * 6.7695)", "抑制车身侧倾刚度", "Y", "C-隐蔽不可见", "p.394明示AHSS弯管+二次加工; 未公开管径壁厚/面积故留空"],
    ]
    case_a_ctx = {
        5: "2011 Honda Accord 前悬架核心结构总成 (ASSY-ACCORD-FSUSP-01)",
        6: "L1_TO_L2_LEAF",
        7: None,
        8: 200000,   # Fig.399 p.365
        9: 5,        # Fig.399 p.365
        10: 0.10,
        11: 18,
        12: "FMVSS/IIHS碰撞传力与操控耐久红线；副车架车身安装硬点冻结；禁止安全承载件无补偿减薄",
    }
    write_bom_workbook(os.path.join(OUT_DIR, "case_a_accord_front_suspension.xlsx"), case_a_rows, case_a_ctx)

    # -------------------------------------------------------------------------
    # 用例 B：2011 Honda Accord LWV 后衣帽架焊接总成（结构/净重/工艺/面积全，无成品报价 -> COST_L3）
    # -------------------------------------------------------------------------
    case_b_rows = [
        [1, "后衣帽架", "—", "K15081.50.1.5100", "Package Tray Asm 后衣帽架焊接总成", 1, "总成工序", None, "welding", None, None, None, None, 86, "电泳", None, "无成品报价-待估算", "连接C柱与后围提升扭转刚度并支撑儿童座椅锚点", "Y", "C-隐蔽不可见", "DOT HS 811 666 Fig.14 p.517 (86点RSW点焊); p.62电泳"],
        [2, "后衣帽架", "K15081.50.1.5100", "K15081.50.1.0306", "Package Tray 后衣帽架主板", 1, "自制件", "BH 280/400", "stamping", 3.8, 0.6, round(0.934 * 1.174, 4), None, 0, "电泳", None, "无成品报价-待估算", "封闭乘员舱与行李厢并承托后窗台饰板", "Y", "C-隐蔽不可见", "Fig.13 p.516: Coil=934x1174mm, t=0.6mm, wt=3.8kg; 孔数未公开留空"],
        [2, "后衣帽架", "K15081.50.1.5100", "K15081.50.1.0307", "Reinf - Rear Package Tray 后加强板", 1, "自制件", "DP 500/800", "stamping", 1.1, 0.6, round(0.300 * 1.355, 4), None, 0, "电泳", None, "无成品报价-待估算", "加强后衣帽架后缘与后围连接刚度", "Y", "C-隐蔽不可见", "Fig.13 p.516: Coil=300x1355mm, t=0.6mm, wt=1.1kg; 孔数未公开留空"],
        [2, "后衣帽架", "K15081.50.1.5100", "K15081.50.1.0308", "Bracket - Package Tray Crossmember LH/RH 支架", 2, "自制件", "BH 280/400", "stamping", 0.2, 0.7, round(0.250 * 0.390, 4), None, 0, "电泳", None, "无成品报价-待估算", "连接衣帽架横梁与侧围内板过渡支架", "N", "C-隐蔽不可见", "Fig.13 p.516: Coil=250x390mm, t=0.7mm, wt=0.2kg, qty=2; 孔数未公开留空"],
        [2, "后衣帽架", "K15081.50.1.5100", "K15081.50.1.0309", "Crossmember - Package Tray 后衣帽架横梁", 1, "自制件", "DP 350/600", "stamping", 1.6, 0.7, round(0.458 * 1.177, 4), None, 0, "电泳", None, "无成品报价-待估算", "承担后部横向抗扭与儿童座椅顶部拉带载荷", "Y", "C-隐蔽不可见", "Fig.13 p.516: Coil=458x1177mm, t=0.7mm, wt=1.6kg; 孔数未公开留空"],
        [2, "后衣帽架", "K15081.50.1.5100", "K15081.50.6.0305", "Package Tray Reinf 局部加强板", 1, "自制件", "BH 280/400", "stamping", 0.5, 0.7, round(0.320 * 0.678, 4), None, 0, "电泳", None, "无成品报价-待估算", "局部补强防振动异响", "N", "C-隐蔽不可见", "Fig.13 p.516: Coil=320x678mm, t=0.7mm, wt=0.5kg; 孔数未公开留空"],
    ]
    case_b_ctx = {
        5: "2011 Honda Accord LWV 后衣帽架焊接总成 (K15081.50.1.5100)",
        6: "L1_TO_L2_LEAF",
        7: None,
        8: 200000,   # Fig.399 p.365
        9: 5,        # Fig.399 p.365
        10: 0.10,
        11: 18,
        12: "FMVSS 225儿童座椅锚点与后部刚度/扭转模态红线；白车身主焊装定位硬点冻结；禁止主承载横梁无补偿减薄",
    }
    write_bom_workbook(os.path.join(OUT_DIR, "case_b_lwv_package_tray.xlsx"), case_b_rows, case_b_ctx)

    # -------------------------------------------------------------------------
    # 用例 C：2011 Honda Accord 后桥总成（天然缺失工艺/具体牌号/板厚/面积/表面处理/报价 -> P0 BLOCKED）
    # -------------------------------------------------------------------------
    case_c_rows = [
        [1, "后桥总成", "—", "ASSY-ACCORD-RAXLE-01", "2011 Honda Accord 后桥总成 (Rear Axle)", 1, "总成工序", None, "assembly", None, None, None, None, None, None, None, None, "多连杆独立后悬架与副车架支撑", "Y", "C-隐蔽不可见", "DOT HS 811 666 App.A p.459 (总重48.659kg)"],
        [2, "后桥总成", "ASSY-ACCORD-RAXLE-01", "CMP-RAXLE-KFRAME-01", "后副车架 K frame", 1, "自制件", "Steel", "stamping", 21.779, None, None, None, None, None, None, None, "后悬架连杆安装副车架", "Y", "C-隐蔽不可见", "App.A p.459 仅公开steel与Stamping & fabrication, 缺具体牌号/料厚/面积/涂装"],
        [2, "后桥总成", "ASSY-ACCORD-RAXLE-01", "CMP-RAXLE-UARM-01", "上横向摆臂 Upper transversal arm", 2, "自制件", "Steel", "stamping", 3.400, None, None, None, None, None, None, None, "控制后轮外倾角", "Y", "C-隐蔽不可见", "App.A p.459 总重6.800kg/2件; 缺具体牌号/料厚/面积/涂装"],
        [2, "后桥总成", "ASSY-ACCORD-RAXLE-01", "CMP-RAXLE-LARM1-01", "下横向主摆臂 Lower transversal arm", 2, "自制件", "Steel", "stamping", 1.000, None, None, None, None, None, None, None, "传递横向与垂向载荷", "Y", "C-隐蔽不可见", "App.A p.459 总重2.000kg/2件; 缺具体牌号/料厚/面积/涂装"],
        [2, "后桥总成", "ASSY-ACCORD-RAXLE-01", "CMP-RAXLE-LARM2-01", "下横向副摆臂 Lower transversal arm secondary", 2, "自制件", "Steel", "stamping", 1.050, None, None, None, None, None, None, None, "辅助定位后轮束角", "Y", "C-隐蔽不可见", "App.A p.459 总重2.100kg/2件; 缺具体牌号/料厚/面积/涂装"],
        [2, "后桥总成", "ASSY-ACCORD-RAXLE-01", "CMP-RAXLE-RARM-01", "后纵臂 Rear control arm", 2, "自制件", "Steel", "stamping", 0.800, None, None, None, None, None, None, None, "承受纵向制动力与牵引力", "Y", "C-隐蔽不可见", "App.A p.459 总重1.600kg/2件; 缺具体牌号/料厚/面积/涂装"],
        [2, "后桥总成", "ASSY-ACCORD-RAXLE-01", "CMP-RAXLE-CASING-01", "后轮轴承座 Casing", 2, "自制件", "Alloy", "casting", 3.400, None, None, None, None, None, None, None, "安装后轮毂轴承", "Y", "C-隐蔽不可见", "App.A p.459 Alloy / Cast, 总重6.800kg/2件; 缺合金牌号/面积/涂装"],
        [2, "后桥总成", "ASSY-ACCORD-RAXLE-01", "CMP-RAXLE-HUB-01", "后轮毂 Hub", 2, "自制件", "Steel", "machining", 2.800, None, None, None, None, None, None, None, "连接制动盘与车轮螺栓", "Y", "C-隐蔽不可见", "App.A p.459 Steel / Machining, 总重5.600kg/2件; 缺牌号/面积/涂装"],
        [2, "后桥总成", "ASSY-ACCORD-RAXLE-01", "CMP-RAXLE-STAB-01", "后稳定杆 Stabilizer bar", 1, "自制件", "Steel", None, 1.980, None, None, None, None, None, None, None, "抑制后轴侧倾", "Y", "C-隐蔽不可见", "App.A p.459 工艺列留空, 缺工艺/具体牌号/面积/涂装"],
    ]
    case_c_ctx = {
        5: "2011 Honda Accord 后桥总成 (ASSY-ACCORD-RAXLE-01)",
        6: "L1_TO_L2_LEAF",
        7: None,
        8: 200000,
        9: 5,
        10: 0.10,
        11: 18,
        12: "FMVSS/IIHS后悬架操控稳定性与碰撞传力红线；禁止安全件无补偿减薄",
    }
    write_bom_workbook(os.path.join(OUT_DIR, "case_c_accord_rear_axle_incomplete.xlsx"), case_c_rows, case_c_ctx)
    print("Generated Case A, Case B, Case C workbooks successfully.")


if __name__ == "__main__":
    main()
