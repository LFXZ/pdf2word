# -*- coding: utf-8 -*-
"""
复现样本：真实网格表格，单元格文字含 居中 / 左对齐 / 右对齐，
列宽与行高均不相等，且整表在页面中居中。
用于验证 PDF→Word 时单元格对齐、列宽、行高的还原。
"""
import os
import fitz

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "table_align_demo.pdf")
CJK = "china-s"


def tw(s, size=10.5):
    return fitz.get_text_length(s, fontname=CJK, fontsize=size)


def wrap(s, width, size=10.5):
    out, cur = [], ""
    for ch in s:
        if cur and tw(cur + ch, size) > width:
            out.append(cur)
            cur = ch
        else:
            cur += ch
    if cur:
        out.append(cur)
    return out


def put(page, x, y, s, size=10.5):
    page.insert_text((x, y), s, fontsize=size, fontname=CJK, overlay=True)


def build():
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    put(page, 60, 60, "表格对齐还原测试：表头居中，第一列居中，第二列左对齐，第三列右对齐。", 10)
    put(page, 60, 82, "整张表格在页面中水平居中，列宽与行高均不相等。", 10)

    cols = [110.0, 190.0, 200.0]
    rows = [26.0, 56.0, 56.0, 44.0]
    x0 = (595 - sum(cols)) / 2      # 47.5 -> 整表居中
    y0 = 120.0
    xs = [x0]
    for w in cols:
        xs.append(xs[-1] + w)
    ys = [y0]
    for h in rows:
        ys.append(ys[-1] + h)

    # 贯通网格线
    for y in ys:
        page.draw_line((xs[0], y), (xs[-1], y), width=0.8)
    for x in xs:
        page.draw_line((x, ys[0]), (x, ys[-1]), width=0.8)

    grid = [
        ["解决方案 考虑因素", "传统系统集成方案", "基于 Web2.0 的 Mashup"],
        ["现有平台要求", "需要传统平台 API 层的支持，如 Java 平台、J2ee、NET 等，集成方式过于复杂",
         "仅需使用基于 Web 的 API 构建应用程序"],
        ["底层集成技术", "使用传统的多次企业集成技术，涉及不同的集成层次",
         "采用 SOA 的思想集成底层系统"],
        ["表现层支持", "传统集成方式下的表现层大多采用静态展现技术",
         "使用 Ajax 技术，调用基于 Web 的 API"],
    ]
    # 每行每列的对齐：表头全居中；其后 第1列居中 / 第2列左 / 第3列右
    aligns = [["center"] * 3] + [["center", "left", "right"]] * 3

    for r, row in enumerate(grid):
        for c, txt in enumerate(row):
            cell = fitz.Rect(xs[c], ys[r], xs[c + 1], ys[r + 1])
            avail = cell.width - 8
            lines = wrap(txt, avail)
            top = cell.y0 + 13
            for i, ln in enumerate(lines):
                w = tw(ln)
                a = aligns[r][c]
                if a == "left":
                    xx = cell.x0 + 4
                elif a == "right":
                    xx = cell.x1 - 4 - w
                else:
                    xx = cell.x0 + (cell.width - w) / 2
                put(page, xx, top + i * 13, ln)

    put(page, 60, ys[-1] + 40,
        "（二十一）数据联邦：异构数据库集成的主要技术有哪些？", 10)
    doc.save(OUT, deflate=True)
    doc.close()
    return OUT


def probe(path):
    import contextlib
    import io
    doc = fitz.open(path)
    page = doc[0]
    with contextlib.redirect_stdout(io.StringIO()):
        f = page.find_tables()
    for ti, t in enumerate(f.tables):
        print(f"table {ti}: bbox={tuple(round(v,1) for v in t.bbox)} "
              f"rows={t.row_count} cols={t.col_count}")
        print("  extract:", t.extract())
        for i, r in enumerate(t.rows):
            h = r.bbox[3] - r.bbox[1]
            print(f"  row{i} h={h:.1f} cells="
                  f"{[tuple(round(v,1) for v in c) if c else None for c in r.cells]}")
    doc.close()


if __name__ == "__main__":
    p = build()
    probe(p)
    print("saved:", p)
