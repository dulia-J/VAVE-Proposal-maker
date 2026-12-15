# -*- coding: utf-8 -*-
import os
import shutil
import subprocess
import sys
from datetime import datetime

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
PY = sys.executable

CASES = [
    ("r1_case_a", "tests/real_boms/case_a_accord_front_suspension.xlsx"),
    ("r1_case_b", "tests/real_boms/case_b_lwv_package_tray.xlsx"),
    ("r1_case_c", "tests/real_boms/case_c_accord_rear_axle_incomplete.xlsx"),
]

for run_id, inp in CASES:
    run_dir = os.path.join(ROOT, "outputs", "audit_trail", run_id)
    final_dir = os.path.join(ROOT, "outputs", "final", run_id)
    shutil.rmtree(run_dir, ignore_errors=True)
    shutil.rmtree(final_dir, ignore_errors=True)
    os.makedirs(run_dir, exist_ok=True)
    ts = datetime.now().isoformat(timespec="seconds")
    log_lines = [f"=== ROUND 1 LIVE RUN: {run_id} | input={inp} | start={ts} ==="]

    cmds = [
        [PY, ".agents/skills/vave-proposal-maker/scripts/pipeline_state.py", "init", "--run-dir", run_dir, "--final-dir", final_dir, "--input", inp],
        [PY, ".agents/skills/vave-p0-p1-intake-cost/scripts/p0_input_validator.py", "--input", inp, "--run-dir", run_dir],
        [PY, ".agents/skills/vave-qa-gatekeeper/scripts/qa_gate_runner.py", "--phase", "P0", "--run-dir", run_dir],
        [PY, ".agents/skills/vave-proposal-maker/scripts/pipeline_state.py", "record-gate", "--run-dir", run_dir, "--phase", "P0"],
        [PY, ".agents/skills/vave-proposal-maker/scripts/pipeline_state.py", "check-unlock", "--run-dir", run_dir, "--phase", "P1"],
        [PY, ".agents/skills/vave-p0-p1-intake-cost/scripts/p1_cost_engine.py", "--run-dir", run_dir],
    ]
    for cmd in cmds:
        proc = subprocess.run(cmd, cwd=ROOT, capture_output=True, text=True, encoding="utf-8")
        log_lines.append("\n$ " + " ".join(cmd))
        log_lines.append(f"RC={proc.returncode}")
        if proc.stdout.strip():
            log_lines.append("STDOUT:\n" + proc.stdout.strip())
        if proc.stderr.strip():
            log_lines.append("STDERR:\n" + proc.stderr.strip())
        if "check-unlock" in cmd and proc.returncode != 0:
            log_lines.append("[ORCHESTRATOR] P1 unlock refused due to P0 gate failure. Verifying P1 direct guard:")
            p1_guard = subprocess.run([PY, ".agents/skills/vave-p0-p1-intake-cost/scripts/p1_cost_engine.py", "--run-dir", run_dir], cwd=ROOT, capture_output=True, text=True, encoding="utf-8")
            log_lines.append(f"P1 GUARD RC={p1_guard.returncode} | STDOUT={p1_guard.stdout.strip()}")
            break

    log_path = os.path.join(run_dir, "run.log")
    with open(log_path, "w", encoding="utf-8") as fp:
        fp.write("\n".join(log_lines) + "\n")
    print(f"Completed {run_id}, log saved to {log_path}")
