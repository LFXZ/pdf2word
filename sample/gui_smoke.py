# -*- coding: utf-8 -*-
"""GUI 端到端冒烟测试：添加文件 -> 后台线程转换 -> 回收结果 -> 自动退出。"""
import os
import sys
from tkinter import messagebox

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
import app  # noqa: E402

messagebox.showinfo = lambda *a, **k: None
messagebox.askyesno = lambda *a, **k: True

DEMO = os.path.join(ROOT, "sample", "sample_demo.pdf")
SCAN = os.path.join(ROOT, "sample", "scanned.pdf")
OUT = os.path.join(ROOT, "sample", "out", "gui_test")

a = app.App()
a._files = [DEMO, SCAN]
a._refresh()
a.v_out.set(OUT)
assert a.v_mode.get() == "auto", "默认应为「还原原样」"
# 精简后的界面不再暴露这些复杂开关
for name in ("v_tables", "v_images", "v_hf", "v_break", "v_exact",
             "v_filter_tbl", "v_textbox", "v_shading", "v_cols"):
    assert not hasattr(a, name), f"界面仍暴露复杂选项：{name}"
assert not a._adv_shown, "更多设置应默认收起"
a.v_dpi.set("100")
a.after(200, a.start)
a.after(6000, lambda: (print("GUI RESULT:", [(r.ok, r.mode, r.pages) for r in a._results]),
                       a.destroy()))
a.mainloop()

files = [os.path.join(OUT, f) for f in ("sample_demo.docx", "scanned.docx")]
assert all(os.path.isfile(f) for f in files), "GUI 未生成全部 docx"
print("GUI SMOKE PASS:", files)
