# -*- coding: utf-8 -*-
"""
VAVE 全量 22 项修复统一回归验收总控 (TC-FIX-01 ~ TC-FIX-22)：
1. run_sprint2_tests.py -> 覆盖 TC-FIX-05 ~ TC-FIX-16
2. run_sprint3_tests.py -> 覆盖 TC-FIX-17 ~ TC-FIX-20 & TC-FIX-22 基础
3. run_sprint4_tests.py -> 覆盖 AST 零耦合、现代合规 TC-FIX-01 ~ TC-FIX-04、TC-FIX-21、TC-FIX-22（含 7 Skill 合规与 8 基线锁）
"""

from __future__ import annotations

import os
import subprocess
import sys
from typing import List, Tuple

ROOT_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", "..", ".."))
QA_SCRIPTS_DIR = os.path.dirname(os.path.abspath(__file__))

if QA_SCRIPTS_DIR not in sys.path:
    sys.path.insert(0, QA_SCRIPTS_DIR)

import run_smoke_tests  # noqa: E402


SUITES: List[Tuple[str, str, List[str]]] = [
    ("Sprint 2", os.path.join(QA_SCRIPTS_DIR, "run_sprint2_tests.py"), [f"TC-FIX-{i:02d}" for i in range(5, 17)]),
    ("Sprint 3", os.path.join(QA_SCRIPTS_DIR, "run_sprint3_tests.py"), ["TC-FIX-17", "TC-FIX-18", "TC-FIX-19", "TC-FIX-20", "TC-FIX-22"]),
    ("Sprint 4", os.path.join(QA_SCRIPTS_DIR, "run_sprint4_tests.py"), ["TC-FIX-01", "TC-FIX-02", "TC-FIX-03", "TC-FIX-04", "TC-FIX-21", "TC-FIX-22"]),
]


def main() -> int:
    print("=================================================================")
    print("VAVE 全量 22 项修复统一验收矩阵 (TC-FIX-01 ~ TC-FIX-22)")
    print("=================================================================")

    passed_ids = set()
    for name, script_path, covered in SUITES:
        print(f"\n>>> Running {name}: {os.path.relpath(script_path, ROOT_DIR)}")
        proc = subprocess.run([sys.executable, script_path], cwd=ROOT_DIR, check=False)
        if proc.returncode != 0:
            print(f"[FAIL] {name} 执行失败 (RC={proc.returncode})")
            return proc.returncode
        passed_ids.update(covered)

    print("\n>>> Running Skill Governance & Baseline Lock (7 Skills + 8 Hashes)")
    run_smoke_tests.test_0_skill_compliance()
    run_smoke_tests.test_4_baseline_unchanged()

    all_ids = [f"TC-FIX-{i:02d}" for i in range(1, 23)]
    missing = [tid for tid in all_ids if tid not in passed_ids]
    print("\n=== TC-FIX-01 ~ TC-FIX-22 验收汇总 ===")
    for tid in all_ids:
        status = "PASS" if tid in passed_ids else "MISSING"
        print(f"  - {tid}: {status}")
    if missing:
        print(f"\n[FAIL] 存在未覆盖修复项: {missing}")
        return 1

    print("\nALL 22 FIXES (TC-FIX-01 ~ TC-FIX-22) VERIFIED PASSED!")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
