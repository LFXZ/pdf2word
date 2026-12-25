# -*- coding: utf-8 -*-
"""
复现样本：模拟「行内若干独立文字框（关键词加框）」被 find_tables 误判成网格表格。
对应真实场景：软考教材里「参与者」「用例」「通讯关联」这类被矩形框圈住的词。
同时放一张真实表格，用于验证过滤规则不会误杀真表格。
"""
import os
import fitz

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "textbox_demo.pdf")
CJK = "china-s"
FONT = fitz.Font(fontname=CJK)


def tw(s: str, size: float) -> float:
    # 内置 CJK Font.text_length 对中文少算宽度，必须用 get_text_length 才与渲染一致
    return fitz.get_text_length(s, fontname=CJK, fontsize=size)


def put(page, x, y, s, size=11, color=(0, 0, 0)):
    page.insert_text((x, y), s, fontsize=size, fontname=CJK, color=color, overlay=True)
    return x + tw(s, size)


def boxed_word(page, x, y, s, size=11, pad=2.0, width=0.8):
    """画一个把词圈起来的矩形文字框，返回 (词结束 x, 框 Rect)。"""
    w, h = tw(s, size), size * 1.35
    r = fitz.Rect(x - pad, y - size + 1 - pad * 0.3,
                  x + w + pad, y - size + 1 + h - 0.6)
    page.draw_rect(r, color=(0, 0, 0), width=width, overlay=True)
    put(page, x, y, s, size)
    return r.x1, r


def boxed_word_lines(page, x, y, s, size=11, pad=2.0, width=0.8):
    """用 4 条独立直线画文字框（另一种常见 PDF 生成方式）。"""
    w, h = tw(s, size), size * 1.35
    top = y - size + 1 - pad * 0.3
    bot = top + h - 0.6
    x0, x1 = x - pad, x + w + pad
    for p1, p2 in (((x0, top), (x1, top)), ((x0, bot), (x1, bot)),
                   ((x0, top), (x0, bot)), ((x1, top), (x1, bot))):
        page.draw_line(p1, p2, width=width)
    put(page, x, y, s, size)
    return x1, fitz.Rect(x0, top, x1, bot)


def build():
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    put(page, 60, 45, "软考在线 www.ikpass.cn 一站式软考复习平台历年真题全部知识点学习计划机考模拟系统", 8,
        color=(0.35, 0.35, 0.35))
    put(page, 210, 100, "一、综合知识", 18, color=(0.2, 0.35, 0.85))
    put(page, 220, 132, "（一）面向对象技术", 13, color=(0.2, 0.35, 0.85))

    lines = [
        "1. 结构化开发方法是一种面向数据流的开发方法。",
        "    Jackson 开发方法是一种面向数据结构的开发方法。",
        "    Booch 和 UML 方法是面向对象的开发方法。",
        "2. 类：是一组具有相同属性、操作、关系、和语义的对象描述",
    ]
    for i, s in enumerate(lines):
        put(page, 60, 175 + i * 24, s, 11)

    # --- 第 1 组：三个并排的小文字框（截图 1 红框里的第 3 条） ---
    y = 300
    x = put(page, 60, y, "3. 用例图中主要包括：", 11)
    for word in ("参与者", "用例", "通讯关联"):
        x, _ = boxed_word(page, x + 4, y, word)
    put(page, x + 6, y, "三个元素", 11)

    # --- 第 2 组：一个长文字框（第 4 条） ---
    y = 330
    x = put(page, 60, y, "4. UML ", 11)
    x, _ = boxed_word(page, x, y, "描述了面向对象分析与设计的结果")
    put(page, x + 6, y, "，它不能指导开发人员如何面向对象分析与设计", 11)

    y = 360
    put(page, 60, y, "5. 传统的程序流程图与 UML 活动图区别在于：程序流程图明确指定了每个活动的先后程序，", 11)
    y = 384
    put(page, 84, y, "而活动图仅描述了活动和必要的工作程序。流程图一般都限于顺序进程，而活动图则可", 11)
    y = 408
    put(page, 84, y, "以支持并发进程。", 11)

    # --- 第 3 组：三个并排的文字框（第 7 条） ---
    y = 440
    x = put(page, 60, y, "7. UML 的结构包括了：", 11)
    for word in ("基本构造块", "公共机制", "把这些构造块放在一起的规则"):
        x, _ = boxed_word(page, x + 4, y, word)
    put(page, x + 6, y, "。", 11)

    y = 470
    put(page, 60, y, "8. 在 UML 所提供的扩展机制：构造型、约束、标记值", 11)

    # --- 第 4 组：用 4 条直线画的文字框（覆盖另一种 PDF 生成方式） ---
    y = 492
    x = put(page, 60, y, "9. UML 用关系把事物结合在一起，", 11)
    x, _ = boxed_word_lines(page, x + 4, y, "依赖关系")
    x = put(page, x + 4, y, "变化和", 11)
    x, _ = boxed_word_lines(page, x + 4, y, "泛化关系")
    put(page, x + 4, y, "描述", 11)

    # --- 真实表格：完整贯通网格线 ---
    x0, y0, x1, y1 = 60, 520, 535, 600
    for r in range(4):
        yy = y0 + r * (y1 - y0) / 3
        page.draw_line((x0, yy), (x1, yy), width=0.7)
    for xx in (x0, 230, 400, x1):
        page.draw_line((xx, y0), (xx, y1), width=0.7)
    grid = [["能力域", "关键活动", "交付物"],
            ["数据质量", "规则定义与监控", "质量报告"],
            ["元数据", "采集与血缘解析", "数据地图"]]
    for r, row in enumerate(grid):
        for c, val in enumerate(row):
            put(page, [66, 236, 406][c], y0 + 20 + r * (y1 - y0) / 3, val, 10)

    put(page, 60, 640, "10. 用例之间的关系有：包含（Include、Use）、扩展（Extend）、泛化（Generalization）", 11)
    doc.save(OUT, deflate=True)
    doc.close()
    return OUT


def probe(path):
    doc = fitz.open(path)
    page = doc[0]
    print("=== find_tables ===")
    with __import__("contextlib").redirect_stdout(__import__("io").StringIO()):
        finder = page.find_tables()
    for i, t in enumerate(finder.tables):
        print(f"[{i}] bbox={tuple(round(v, 1) for v in t.bbox)} "
              f"rows={t.row_count} cols={t.col_count}")
        print("    extract =", t.extract())
        print("    cells   =", [tuple(round(v, 1) for v in c) for c in (t.cells or [])][:8])
    print("\n=== drawings (rect-ish) ===")
    for d in page.get_drawings():
        r = fitz.Rect(d["rect"])
        items = [it[0] for it in d["items"]]
        print(f"  rect={tuple(round(v, 1) for v in r)} type={d['type']} items={items[:6]} "
              f"width={d.get('width')}")
    print("\n=== text lines overlapping each table bbox ===")
    for i, t in enumerate(finder.tables):
        tb = fitz.Rect(t.bbox)
        print(f"-- table {i} --")
        for b in page.get_text("dict")["blocks"]:
            if b.get("type") != 0:
                continue
            for ln in b["lines"]:
                r = fitz.Rect(ln["bbox"])
                if (r & tb).get_area() > 0:
                    txt = "".join(s["text"] for s in ln["spans"])
                    print(f"   line x={r.x0:.1f}..{r.x1:.1f} y={r.y0:.1f}  "
                          f"cross_left={r.x0 < tb.x0 - 2} cross_right={r.x1 > tb.x1 + 2} "
                          f"| {txt[:70]}")
    doc.close()


if __name__ == "__main__":
    probe(build())
    print("\nsaved:", OUT)
