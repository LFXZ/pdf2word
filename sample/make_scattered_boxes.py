# -*- coding: utf-8 -*-
"""
复现样本（2026-11-10 用户截图）：文字框散落在多行正文中，
且这些框共享同一组列边界 —— PyMuPDF find_tables() 会把它们拼成一张
「多行多列的大网格表」，把正文与框内文字切碎塞进单元格（截图图 1）。

产出三份 PDF：
  scattered_boxes_demo.pdf  框彼此分离、不共享边界（应全部还原成字符边框，无表格）
  grid_boxes_demo.pdf       框共享列边界、同排共边（触发单行伪表格；另含一张逐格矩形真表格）
  biggrid_boxes_demo.pdf    再加贯通竖线，find_tables 把十几行正文拼成一张 16x3 大网格
                             （最贴近 2026-11-10 用户截图图 1 的现象）
"""
import contextlib
import io
import os
import sys

import fitz

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)

CJK = "china-s"
BLACK = (0, 0, 0)
RED = (0.85, 0.1, 0.1)
BLUE = (0.2, 0.35, 0.85)
COLS = [230, 300, 370, 440, 510]


def tw(s: str, size: float) -> float:
    return fitz.get_text_length(s, fontname=CJK, fontsize=size)


def put(page, x, y, s, size=11, color=BLACK):
    page.insert_text((x, y), s, fontsize=size, fontname=CJK, color=color, overlay=True)
    return x + tw(s, size)


def boxed(page, x, y, s, size=11, pad=2.0, width=0.8, color=BLACK):
    w, h = tw(s, size), size * 1.35
    r = fitz.Rect(x - pad, y - size + 1 - pad * 0.3,
                  x + w + pad, y - size + 1 + h - 0.6)
    page.draw_rect(r, color=color, width=width, overlay=True)
    put(page, x, y, s, size, color)
    return r.x1, r


def grid_box(page, col, y, s, size=11, color=BLACK):
    """按固定列边界画框；相邻框共边，正是 find_tables 会误并成网格的形态。"""
    top = y - size + 1
    bot = top + size * 1.35 - 0.6
    span = 1
    while col + span < len(COLS) and COLS[col + span] - COLS[col] < tw(s, size) + 6:
        span += 1
    end = min(col + span, len(COLS) - 1)
    r = fitz.Rect(COLS[col], top, COLS[end], bot)
    page.draw_rect(r, color=color, width=0.8, overlay=True)
    put(page, COLS[col] + 3, y, s, size, color)
    return end, r


ROWS = [
    (140, "1. 结构化开发方法是一种", ["面向数据流的"], "开发方法。", BLACK),
    (164, "Jackson 方法是一种", ["面向数据结构的"], "开发方法。", BLACK),
    (188, "Booch 和 UML 方法是", ["面向对象"], "的开发方法。", BLACK),
    (212, "2. 类：是一组具有相同属性、操作、关系、和语义的对象描述", [], "", BLACK),
    (236, "接口：是描述类或构件的一个服务的操作", [], "", BLACK),
    (260, "构件：是遵从一组接口规范且付诸实现的物理的、可替换的软件模块", [], "", BLACK),
    (284, "3. 用例图中主要包括：", ["参与者", "用例", "通讯关联"], "三个元素", RED),
    (308, "4. UML", ["描述了面向对象分析与设计的结果"], "，它不能指导开发", BLACK),
    (332, "5. 传统的程序流程图与 UML 活动图区别在于先后顺序", [], "", BLACK),
    (356, "6. UML 的结构包括了：", ["基本构造块", "公共机制", "规则"], "", BLACK),
    (380, "7. UML 公共机制主要有：详细说明、修饰、通用划分、扩展机制", [], "", BLACK),
    (404, "8. 在 UML 所提供的扩展机制：构造型、约束、标记值", [], "", BLACK),
    (428, "9. UML 之间的关系：", [], "", BLACK),
    (452, "10. UML 用关系", ["依赖关系"], "描述事物变化的影响", BLACK),
    (476, "语义，", ["泛化关系"], "描述特殊元素可替换一般元素", RED),
]


def header(page):
    put(page, 210, 60, "一、综合知识", 18, BLUE)
    put(page, 80, 95, "（一）面向对象技术", 13, BLUE)


def real_table(page):
    """逐格矩形画的真表格（v1.4 修过的那种）。"""
    xs = [60, 200, 340, 535]
    ys = [520, 552, 584, 616]
    grid = [["能力域", "关键活动", "交付物"],
            ["数据质量", "规则定义与监控", "质量报告"],
            ["元数据", "采集与血缘解析", "数据地图"]]
    for r in range(3):
        for c in range(3):
            page.draw_rect(fitz.Rect(xs[c], ys[r], xs[c + 1], ys[r + 1]),
                           color=BLACK, width=0.7, overlay=True)
            put(page, xs[c] + 6, ys[r] + 24, grid[r][c], 10)


def build_scattered():
    path = os.path.join(HERE, "scattered_boxes_demo.pdf")
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    header(page)
    for y, prefix, words, suffix, color in ROWS:
        x = put(page, 60, y, prefix, 11, color)
        for i, w in enumerate(words):
            if i:
                x = put(page, x + 2, y, "、", 11, color)
            x, _ = boxed(page, x + 3, y, w, 11, color=color)
        if suffix:
            put(page, x + 5, y, suffix, 11, color)
    real_table(page)
    doc.save(path, deflate=True)
    doc.close()
    return path


def build_grid():
    path = os.path.join(HERE, "grid_boxes_demo.pdf")
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    header(page)
    for y, prefix, words, suffix, color in ROWS:
        put(page, 60, y, prefix, 11, color)
        col = 0
        for w in words:
            col, r = grid_box(page, col, y, w, 11, color)
        if suffix:
            put(page, r.x1 + 5, y, suffix, 11, color)
    real_table(page)
    doc.save(path, deflate=True)
    doc.close()
    return path


def build_biggrid():
    """贯通竖线 + 各行的框边，复现「多行正文被拼成一张大网格表」。"""
    path = os.path.join(HERE, "biggrid_boxes_demo.pdf")
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    header(page)
    for x in COLS:
        page.draw_line((x, 130), (x, 490), width=0.5)
    for y, prefix, words, suffix, color in ROWS:
        put(page, 60, y, prefix, 11, color)
        col, last = 0, None
        for w in words:
            col, last = grid_box(page, col, y, w, 11, color)
        if suffix and last:
            put(page, last.x1 + 5, y, suffix, 11, color)
    real_table(page)
    doc.save(path, deflate=True)
    doc.close()
    return path


def probe(path):
    import converter as cv

    page = fitz.open(path)[0]
    blocks = page.get_text("dict")["blocks"]
    hs, vs, rects = cv._draw_segments(page)
    with contextlib.redirect_stdout(io.StringIO()):
        tables = page.find_tables().tables

    print("\n=== %s : find_tables %d ===" % (os.path.basename(path), len(tables)))
    for i, t in enumerate(tables):
        tb = cv._rect(t.bbox)
        bad, boxes = cv._is_false_table(t, tb, blocks, hs, vs, rects)
        print(f"[{i}] bbox={tuple(round(v, 1) for v in t.bbox)} "
              f"rows={t.row_count} cols={t.col_count} "
              f"detached={len(cv._detached_rects(rects, tb))} "
              f"full_grid={cv._grid_full_lines(hs, vs, tb)} "
              f"IS_FALSE={bad}")
        print("    extract =", t.extract())


if __name__ == "__main__":
    for p in (build_scattered(), build_grid(), build_biggrid()):
        probe(p)
    print("\nsaved in", HERE)
