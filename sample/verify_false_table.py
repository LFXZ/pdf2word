# -*- coding: utf-8 -*-
"""回归保护：逐格矩形画法的真表格不得被误判成装饰文字框。

真实教材里「同一行多个单元格」常被提取成一条横跨多列的 text line；
v1.3 会因此把整张表剔除（边框全丢、文字散排）。这里显式注入该场景，
并对照旧版判据，确保修复不回退、且不放松对文字框假表格的剔除。
"""
import contextlib
import io
import os
import sys

import fitz

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)
import converter as cv  # noqa: E402


def old_is_false(table, tb, blocks, hs, vs, rects):
    """v1.3 的判别：单条线段必须贯通整表，否则视为「没有网格」。"""
    lines = []
    for b in blocks:
        if b.get("type") != 0:
            continue
        for ln in b.get("lines", []):
            if not any(s.get("text", "").strip() for s in ln.get("spans", [])):
                continue
            r = cv._rect(ln["bbox"])
            if not (r & tb).is_empty:
                lines.append(r)
    if not lines:
        return False, []
    cross = any(r.x0 < tb.x0 - 2 or r.x1 > tb.x1 + 2 for r in lines)
    xbounds = sorted({round(c[0], 1) for c in (table.cells or [])}
                     | {round(c[2], 1) for c in (table.cells or [])})
    span_cross = False
    if len(xbounds) >= 3:
        for r in lines:
            if sum(1 for i in range(len(xbounds) - 1)
                   if r.x0 < xbounds[i + 1] - 1 and r.x1 > xbounds[i] + 1) >= 2:
                span_cross = True
                break
    if not (cross or span_cross):
        return False, []
    full_h = any(tb.y0 - 2 <= y <= tb.y1 + 2 and a <= tb.x0 + 2 and b >= tb.x1 - 2
                 for y, a, b in hs)
    full_v = any(tb.x0 - 2 <= x <= tb.x1 + 2 and a <= tb.y0 + 2 and b >= tb.y1 - 2
                 for x, a, b in vs)
    no_grid = not (full_h and full_v)
    detached = cv._detached_rects(rects, tb)
    return bool(no_grid or detached), detached


def inject_cross_line(tb):
    """模拟真实 PDF 里跨越多个列区间的一条文本行。"""
    box = (tb.x0 + 3, tb.y0 + 8, tb.x1 - 3, tb.y0 + 20)
    return {"type": 0, "bbox": box,
            "lines": [{"bbox": box, "spans": [{"text": "跨列表头文字"}]}]}


def main():
    pdf = fitz.open(os.path.join(HERE, "slash_table_demo.pdf"))
    page = pdf[0]
    blocks = page.get_text("dict")["blocks"]
    hs, vs, rects = cv._draw_segments(page)
    with contextlib.redirect_stdout(io.StringIO()):
        tables = page.find_tables().tables
    t = tables[0]                       # 逐格矩形画法
    tb = cv._rect(t.bbox)
    injected = blocks + [inject_cross_line(tb)]

    assert not cv._grid_lacks_full_lines(hs, vs, tb), "新版拼接判定应认为网格贯通"
    assert old_is_false(t, tb, injected, hs, vs, rects)[0] is True, \
        "旧版应在此场景误杀真表格（用于确认测试确实复现了问题）"
    assert cv._is_false_table(t, tb, injected, hs, vs, rects)[0] is False, \
        "新版必须保留这张逐格矩形真表格"
    print("PASS  跨列长文本行 + 逐格矩形表格：旧版误杀 -> 新版保留")

    tbx = fitz.open(os.path.join(HERE, "textbox_demo.pdf"))[0]
    bb = tbx.get_text("dict")["blocks"]
    h2, v2, r2 = cv._draw_segments(tbx)
    with contextlib.redirect_stdout(io.StringIO()):
        fake = tbx.find_tables().tables
    verdict = [cv._is_false_table(x, cv._rect(x.bbox), bb, h2, v2, r2)[0]
               for x in fake]
    assert verdict == [True, True, False], f"文字框假表格判别回退：{verdict}"
    print("PASS  文字框假表格仍剔除 2 处，真表格仍保留")


if __name__ == "__main__":
    main()
    print("ALL FALSE-TABLE CHECKS PASSED")
