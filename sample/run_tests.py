# -*- coding: utf-8 -*-
"""一键重建样例输出并运行全部离线回归（不依赖个人 PDF）。"""
from __future__ import annotations

import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)

from converter import Options, convert_pdf  # noqa: E402

OUT = os.path.join(HERE, "out")
os.makedirs(OUT, exist_ok=True)

JOBS = [
    ("sample_demo.pdf", "layout.docx"),
    ("sample_demo.pdf", "editable.docx"),
    ("sample_demo.pdf", "auto.docx"),
    ("sample_demo.pdf", "image.docx"),
    ("textbox_demo.pdf", "textbox_layout.docx"),
    ("textbox_demo.pdf", "textbox_editable.docx"),
    ("table_align_demo.pdf", "table_align_layout.docx"),
    ("table_align_demo.pdf", "table_align_editable.docx"),
    ("slash_table_demo.pdf", "slash_layout.docx"),
    ("slash_table_demo.pdf", "slash_editable.docx"),
]
for _pdf in ("textbox_demo.pdf", "scattered_boxes_demo.pdf",
             "grid_boxes_demo.pdf", "biggrid_boxes_demo.pdf"):
    for _mode in ("layout", "editable"):
        JOBS.append((_pdf, f"{os.path.splitext(_pdf)[0]}_{_mode}.docx"))

print("== 生成样例输出 ==")
for pdf, name in JOBS:
    mode = "editable" if name.endswith("editable.docx") else "layout"
    r = convert_pdf(os.path.join(HERE, pdf), os.path.join(OUT, name), Options(mode=mode))
    assert r.ok, f"{pdf} -> {name} 失败：{r.error}"

print("== 运行回归脚本 ==")
SCRIPTS = [
    "verify.py",
    "verify_layout.py",
    "verify_textbox.py",
    "verify_false_table.py",
    "verify_scattered_boxes.py",
    "verify_table_align.py",
    "verify_slash_table.py",
    "verify_simple_ui.py",
    "gui_smoke.py",
]
failed = []
for name in SCRIPTS:
    p = os.path.join(HERE, name)
    if not os.path.isfile(p):
        continue
    r = subprocess.run([sys.executable, p], cwd=ROOT, capture_output=True,
                       text=True, encoding="utf-8", errors="replace")
    tail = (r.stdout.strip().splitlines() or [""])[-1]
    print(f"  [{'PASS' if r.returncode == 0 else 'FAIL'}] {name}  {tail[:80]}")
    if r.returncode != 0:
        failed.append(name)
        print(r.stdout[-800:])
        print(r.stderr[-800:])

if failed:
    print("\nFAILED:", ", ".join(failed))
    raise SystemExit(1)
print(f"\nALL {len(SCRIPTS)} SCRIPTS PASSED")
