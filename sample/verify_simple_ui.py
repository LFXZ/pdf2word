# -*- coding: utf-8 -*-
"""v1.8 精简界面回归：默认帮助只留常用项、调参项隐藏但仍可用、默认转换仍是还原原样。"""
from __future__ import annotations

import os
import subprocess
import sys
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
import converter  # noqa: E402

SIMPLE = ("--mode", "--password", "--recursive", "-o", "--output")
HIDDEN = ("--no-tables", "--keep-false-tables", "--no-text-boxes", "--no-images",
          "--keep-watermark", "--no-shading", "--keep-header-footer",
          "--no-exact-style", "--drop-hf-in-layout", "--no-page-break",
          "--columns", "--dpi")

basic = converter.build_parser(advanced=False).format_help()
full = converter.build_parser(advanced=True).format_help()
for f in SIMPLE:
    assert f in basic, f"常用参数丢失：{f}"
for f in HIDDEN:
    assert f not in basic, f"复杂参数仍暴露在默认帮助里：{f}"
    assert f in full, f"高级帮助缺少参数：{f}"
print("[OK] --help 精简 / --advanced-help 完整")

# 隐藏开关仍然真的可用（回归脚本依赖它们）
for flag in ("--no-shading", "--keep-watermark", "--drop-hf-in-layout",
             "--no-exact-style", "--keep-false-tables"):
    a = converter.build_parser().parse_args(["x.pdf", flag])
    assert a is not None
print("[OK] 高级开关功能保留")

r = subprocess.run([sys.executable, os.path.join(ROOT, "converter.py"), "--help"],
                   capture_output=True, text=True, encoding="utf-8", errors="replace")
assert r.returncode == 0 and "--no-shading" not in r.stdout
r = subprocess.run([sys.executable, os.path.join(ROOT, "converter.py"), "--advanced-help"],
                   capture_output=True, text=True, encoding="utf-8", errors="replace")
assert r.returncode == 0 and "--no-shading" in r.stdout
print("[OK] CLI --help / --advanced-help 退出码与内容")

# 默认参数 = 尽量还原原样
o = converter.Options()
assert (o.mode, o.exact_style, o.detect_tables, o.filter_false_tables,
        o.keep_text_boxes, o.keep_images, o.keep_shading, o.drop_watermark,
        o.keep_page_breaks, o.layout_keep_hf, o.columns) == (
        "auto", True, True, True, True, True, True, True, True, True, "auto")
print("[OK] Options 默认全部按最佳还原效果固定")

# 无参数（拖拽 bat 的等价路径）转换仍成功且走 layout
DEMO = os.path.join(ROOT, "sample", "sample_demo.pdf")
OUT = os.path.join(ROOT, "sample", "out", "simple_ui")
os.makedirs(OUT, exist_ok=True)
rc = converter.main([DEMO, "-o", OUT])
assert rc == 0, "默认转换失败"
dst = os.path.join(OUT, "sample_demo.docx")
assert os.path.isfile(dst)
with zipfile.ZipFile(dst) as z:
    assert z.testzip() is None and "word/document.xml" in z.namelist()
res = converter.convert_pdf(DEMO, os.path.join(OUT, "auto_check.docx"))
assert res.ok and res.mode == "layout", f"默认模式异常：{res.mode} {res.error}"
print(f"[OK] 默认转换 mode={res.mode} 页={res.pages} 表={res.tables} 图={res.images}")

print("SIMPLE UI PASS")
