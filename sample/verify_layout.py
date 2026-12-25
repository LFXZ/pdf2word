# -*- coding: utf-8 -*-
"""验证 layout 模式：Word 段落理论坐标 vs PDF 原始坐标的误差。"""
import os
import sys
import statistics
import fitz
from docx import Document
from docx.oxml.ns import qn

BASE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(BASE)
PDF = os.path.join(BASE, "sample_demo.pdf")
DOCX = sys.argv[1] if len(sys.argv) > 1 else os.path.join(BASE, "out", "layout.docx")


def pdf_lines():
    doc = fitz.open(PDF)
    per_page = []
    for page in doc:
        rows = []
        for b in page.get_text("dict")["blocks"]:
            if b.get("type") != 0:
                continue
            for ln in b["lines"]:
                t = "".join(s["text"] for s in ln["spans"]).strip()
                if t:
                    rows.append((t, ln["bbox"][1], ln["bbox"][0],
                                 max(s["size"] for s in ln["spans"])))
        rows.sort(key=lambda r: (r[1], r[2]))
        per_page.append(rows)
    doc.close()
    return per_page


def pt(v):
    return v.pt if hasattr(v, "pt") else 0.0


def main():
    d = Document(DOCX)
    sec = d.sections[0]
    print(f"页面 {sec.page_width.pt:.1f} x {sec.page_height.pt:.1f} pt, "
          f"边距 L{sec.left_margin.pt:.1f} R{sec.right_margin.pt:.1f} "
          f"T{sec.top_margin.pt:.1f} B{sec.bottom_margin.pt:.1f}")
    print("docGrid 残留:", sec._sectPr.find(qn("w:docGrid")) is not None)
    print(f"段落={len(d.paragraphs)} 表格={len(d.tables)} 图片={len(d.inline_shapes)}")

    pages = pdf_lines()
    # Word 段落按分页符分组
    word_pages = [[]]
    for p in d.paragraphs:
        pPr = p._p.pPr
        pb = pPr is not None and pPr.find(qn("w:pageBreakBefore")) is not None
        if pb and word_pages[-1]:
            word_pages.append([])
        pf = p.paragraph_format
        before = pt(pf.space_before)
        lh = pt(pf.line_spacing)
        word_pages[-1].append((p.text.strip(), before, lh, pt(pf.left_indent)))
    print("Word 页分组数:", len(word_pages))

    table_heights = [sum(pt(r.height) for r in t.rows if r.height) for t in d.tables]
    ti = 0
    errs_y, errs_x, errs_size = [], [], []
    detail = []
    for pi, wpage in enumerate(word_pages):
        cursor = 0.0
        pdf_rows = pages[min(pi, len(pages) - 1)]
        matched = 0
        for text, before, lh, li in wpage:
            y = cursor + before
            extra = 0.0
            if not text and abs(lh - 1.0) < 0.01 and ti < len(table_heights):
                extra = table_heights[ti]  # 表格紧跟 anchor 段落，占据其自身高度
                ti += 1
            cursor = y + (lh if lh > 0 else 0) + extra
            if not text:
                continue
            # 在 PDF 中按文本前缀找对应行
            hit = next((r for r in pdf_rows if r[0].startswith(text[:8]) or
                        text.startswith(r[0][:8])), None)
            if hit is None:
                continue
            matched += 1
            errs_y.append(abs(y - hit[1]))
            errs_x.append(abs(li - hit[2]))
            detail.append((abs(y - hit[1]), pi + 1, text[:18], y, hit[1]))
            if matched <= 3:
                print(f"  P{pi+1} '{text[:16]}' Word y={y:.1f}/x={li:.1f} "
                      f"vs PDF y={hit[1]:.1f}/x={hit[2]:.1f}")
        print(f"  第{pi+1}页 匹配 {matched} 行")

    def stat(name, arr):
        if arr:
            print(f"{name}: 平均 {statistics.mean(arr):.1f} pt, "
                  f"中位 {statistics.median(arr):.1f} pt, 最大 {max(arr):.1f} pt, n={len(arr)}")

    for e, pg, t, wy, py in sorted(detail, reverse=True)[:5]:
        print(f"  偏差 top: P{pg} '{t}' Word={wy:.1f} PDF={py:.1f} Δ={e:.1f}")
    stat("垂直误差", errs_y)
    stat("水平误差", errs_x)
    assert len(errs_y) >= 10, "匹配行数不足"
    assert statistics.median(errs_y) < 12, "垂直误差过大"
    assert statistics.median(errs_x) < 12, "水平误差过大"
    print("LAYOUT GEOMETRY PASS")


if __name__ == "__main__":
    main()
