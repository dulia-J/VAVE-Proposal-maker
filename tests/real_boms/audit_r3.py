import json, os, openpyxl

for rid in ["r3_case_a", "r3_case_b"]:
    print("====================================", rid)
    with open(f"outputs/audit_trail/{rid}/P1/p1_cost_baseline.json", "r", encoding="utf-8") as f:
        p1 = json.load(f)
    print(f"P1: mode={p1['cost_mode']}, anchor={p1['total_anchor_cny']}, est_sum={p1['est_index_sum']}, ci_sum={p1['ci_sum']}, ys={p1['yellow_signs']}")
    for ln in p1["lines"]:
        print(f"  {ln['part_no']}: ci={ln['ci_share']*100:.2f}%, eff_cny={ln['effective_cost_cny']}")
    with open(f"outputs/audit_trail/{rid}/P2/p2c_value_matrix.json", "r", encoding="utf-8") as f:
        p2c = json.load(f)
    print("P2c functions:")
    for fn in p2c["function_diagnosis"]:
        print(f"  {fn['fn_id']}: CI_nec={fn['ci_nec']*100:.2f}%, FI={fn['fi_avg']*100:.2f}%, VI={fn['vi_func']:.3f}, ch={fn['channel']}, tanaka={fn['tanaka_zone']}")
    with open(f"outputs/audit_trail/{rid}/P4/p4_full_evaluation_incl_reject.json", "r", encoding="utf-8") as f:
        p4f = json.load(f)
    rej = [(r["idea_id"], r["stage1_gate"], r["weighted_score"], r["reject_reason"]) for r in p4f["evaluations"] if r["stage1_gate"] == "REJECT"]
    print("P4 audit_trail REJECT rows:", rej)
    wb = openpyxl.load_workbook(f"outputs/final/{rid}/P4_Final_Evaluation_and_FMEA.xlsx", data_only=False)
    ws = wb["P4-基准对照评价与FMEA"]
    print(f"Final XLSX: sheets={wb.sheetnames}, P4={ws.max_row}x{ws.max_column}")
    decs = {}
    for r in range(7, 23):
        v = str(ws.cell(r, 14).value or "")
        if v:
            k = v.split()[0]
            decs[k] = decs.get(k, 0) + 1
    print("Final XLSX Col N decision counts:", decs)
    print("Final dir files:", sorted(os.listdir(f"outputs/final/{rid}")))
