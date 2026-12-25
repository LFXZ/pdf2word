# -*- coding: utf-8 -*-
"""
复现样本：软考教材「斜线表头 + 多列长文本」真实表格。
对应截图：正文下方两张 3 列表格，左上角单元格用对角线分成
「解决方案」/「考虑因素」；转换后第一张表格整个丢失边框变成散文本。

两种 PDF 画线方式都覆盖：
  cells : 每个单元格一个矩形（很多 Word/排版工具转 PDF 是这样）
  lines : 贯通整表的长横竖线
"""
import contextlib
import io
import os
import sys

import fitz

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
OUT = os.path.join(HERE, "slash_table_demo.pdf")
CJK = "china-s"
sys.path.insert(0, ROOT)


def tw(s: str, size: float) -> float:
    return fitz.get_text_length(s, fontname=CJK, fontsize=size)


def put(page, x, y, s, size=10.5, color=(0, 0, 0)):
    page.insert_text((x, y), s, fontsize=size, fontname=CJK, color=color, overlay=True)
    return x + tw(s, size)


def wrap(s: str, width: float, size: float) -> list:
    out, cur = [], ""
    for ch in s:
        if cur and tw(cur + ch, size) > width:
            out.append(cur)
            cur = ch
        else:
            cur += ch
    if cur:
        out.append(cur)
    return out or [""]


def put_cell(page, x0, x1, y0, y1, s, size=9.5):
    """在单元格内按宽度自动折行并居中，保证文字不越出网格。"""
    segs = wrap(s, (x1 - x0) - 10, size)
    lh = size * 1.45
    top = y0 + max(4, ((y1 - y0) - len(segs) * lh) / 2) + size
    for i, seg in enumerate(segs):
        put(page, max(x0 + 5, (x0 + x1 - tw(seg, size)) / 2),
            top + i * lh, seg, size)


def draw_grid(page, x0, y0, colw, rowh, mode):
    xs = [x0]
    for w in colw:
        xs.append(xs[-1] + w)
    ys = [y0]
    for h in rowh:
        ys.append(ys[-1] + h)
    if mode == "cells":
        for r in range(len(rowh)):
            for c in range(len(colw)):
                page.draw_rect(fitz.Rect(xs[c], ys[r], xs[c + 1], ys[r + 1]),
                               color=(0, 0, 0), width=0.7)
    else:
        for yy in ys:
            page.draw_line((x0, yy), (xs[-1], yy), width=0.7)
        for xx in xs:
            page.draw_line((xx, y0), (xx, ys[-1]), width=0.7)
    return xs, ys


def slash_header(page, xs, ys):
    """左上角单元格画对角线，右上「解决方案」、左下「考虑因素」。"""
    x0, x1, y0, y1 = xs[0], xs[1], ys[0], ys[1]
    page.draw_line((x0, y0), (x1, y1), color=(0, 0, 0), width=0.7)
    put(page, x1 - tw("解决方案", 9.5) - 5, y0 + 15, "解决方案", 9.5)
    put(page, x0 + 5, y1 - 7, "考虑因素", 9.5)


def fill_table(page, xs, ys, head, rows, slash=True):
    if slash:
        slash_header(page, xs, ys)
    for c, val in enumerate(head[1:], start=1):
        put_cell(page, xs[c], xs[c + 1], ys[0], ys[1], val, 10)
    # 同一行所有单元格共用 baseline：真实 PDF 常因此被 PyMuPDF 合并成一条
    # 横跨多列的 text line，正是旧版误判表格 / 判错单元格对齐的触发条件。
    size, lh = 9.5, 9.5 * 1.45
    for r, row in enumerate(rows, start=1):
        segs = [wrap(row[c], (xs[c + 1] - xs[c]) - 10, size)
                for c in range(len(row))]
        nmax = max(len(s) for s in segs)
        top = ys[r] + max(4, ((ys[r + 1] - ys[r]) - nmax * lh) / 2) + size
        for c, parts in enumerate(segs):
            for i, seg in enumerate(parts):
                put(page, max(xs[c] + 5, (xs[c] + xs[c + 1] - tw(seg, size)) / 2),
                    top + i * lh, seg, size)


def build():
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)

    # ---- 正文（贴近截图） ----
    put(page, 88, 62, "Web 协议—Mashup 的数据传输：最典型的就是 XMP-RPC、SOAP 与 REST。", 11)
    put(page, 66, 94, "5.", 12, color=(0.15, 0.3, 0.9))
    put(page, 88, 94, "Mashup 存在问题：", 12, color=(0.15, 0.3, 0.9))
    body = [
        ("① 数据质量的挑战。因为 Mashup 的数据源主要来自第三方的 Web 服务提", 128, 130),
        ("供商，Mashup 服务本身并不产生这些数据，而是依赖于这些数据，如何保证数据的质量", 110, 154),
        ("是 Mashup 面临的一大挑战", 110, 178),
        ("② 安全性的挑战。Mashup 应用程序使用了大量了来自第三方的 API，只要通过", 128, 202),
        ("API 认证，即可访问甚至修改源数据提供者的数据库，对源 Web 服务的数据安全以及", 110, 226),
        ("用户的账户安全带来挑战", 110, 250),
        ("③ 社会问题的挑战，API 的使用使得 Web 服务的数据在自己未知的情况下在", 128, 274),
        ("Mashup 应用程序以及用户之间传播，知识产权相关费用等", 110, 298),
    ]
    for txt, x, y in body:
        put(page, x, y, txt, 10.5)

    # ---- 表 1：逐格矩形 + 斜线表头 ----
    x0, y0 = 60, 322
    colw = [110, 190, 175]
    rowh = [48, 52, 52, 52, 52]
    xs, ys = draw_grid(page, x0, y0, colw, rowh, "cells")
    fill_table(page, xs, ys,
               ["", "传统系统中间件集成方案", "基于 SOA 的集成方式"],
               [["拟采取的集成技术", "涉及到不同的集成层次，集成方法复杂多样性",
                 "将现有系统看成抽象的服务提供者，集成方法统一明确"],
                ["对企业集成要求的符合程度", "不同层次的集成方法关注点不同，功能组合方面能力较弱",
                 "强调功能的暴露和服务的组合，便于增值服务"],
                ["集成系统的体系结构", "一般为中心辐射性，系统耦合度较高",
                 "基于总线的体系结构，系统之间的耦合度较低"],
                ["集成系统的可扩展性", "遗产系统集成方法多样，系统耦合度高，可扩展性差",
                 "集成系统具有模块化、松耦合的特点，可扩展性高"]])

    # ---- 表 2：贯通长线 + 斜线表头 ----
    x0b, y0b = 60, 610
    colw2 = [110, 180, 185]
    rowh2 = [48, 52, 52]
    xs2, ys2 = draw_grid(page, x0b, y0b, colw2, rowh2, "lines")
    fill_table(page, xs2, ys2,
               ["", "传统系统集成方案", "基于 Web2.0 的 Mashup 的技术"],
               [["对现有平台和系统的要求", "需要传统平台 API 层的支持，如 Java 平台、J2ee、.NET 等，集成方式过于复杂",
                 "仅需要使用基于 Web 的 API 构建应用程序，集成方式简单"],
                ["底层集成技术支持", "使用传统的多次企业集成技术，涉及不同的集成层次",
                 "采用 SOA 的思想集成底层系统，强调功能的暴露和服务的组合"]])

    doc.save(OUT, deflate=True)
    doc.close()
    return OUT


def probe(path):
    import converter as cv
    doc = fitz.open(path)
    page = doc[0]
    blocks = page.get_text("dict")["blocks"]
    hs, vs, rects = cv._draw_segments(page)
    print("hs=", len(hs), "vs=", len(vs), "rects=", len(rects))
    with contextlib.redirect_stdout(io.StringIO()):
        finder = page.find_tables()
    print("=== find_tables:", len(finder.tables), "===")
    for i, t in enumerate(finder.tables):
        tb = cv._rect(t.bbox)
        cells, keep = cv._table_cells(t, with_keep=True)
        bad, boxes = cv._is_false_table(t, tb, blocks, hs, vs, rects)
        lines = [cv._rect(ln["bbox"]) for b in blocks if b.get("type") == 0
                 for ln in b.get("lines", [])
                 if any(s.get("text", "").strip() for s in ln.get("spans", []))
                 and not (cv._rect(ln["bbox"]) & tb).is_empty]
        cross = [r for r in lines if r.x0 < tb.x0 - 2 or r.x1 > tb.x1 + 2]
        xbounds = sorted({round(c[0], 1) for c in (t.cells or [])}
                         | {round(c[2], 1) for c in (t.cells or [])})
        span = [r for r in lines
                if sum(1 for j in range(len(xbounds) - 1)
                       if r.x0 < xbounds[j + 1] - 1 and r.x1 > xbounds[j] + 1) >= 2]
        print(f"\n[{i}] bbox={tuple(round(v, 1) for v in tb)} rows={t.row_count} "
              f"cols={t.col_count} keep={keep}")
        print("    extract[0] =", (t.extract() or [[]])[0])
        print(f"    cross={len(cross)} span_cross={len(span)} "
              f"no_grid={cv._grid_lacks_full_lines(hs, vs, tb)} "
              f"detached={len(cv._detached_rects(rects, tb))}")
        print(f"    >>> IS_FALSE_TABLE = {bad}")
    doc.close()


if __name__ == "__main__":
    probe(build())
    print("\nsaved:", OUT)
