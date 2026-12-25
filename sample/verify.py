# -*- coding: utf-8 -*-
"""自测：读回生成的 docx，校验段落/表格/图片/分页/页眉页脚过滤。"""
import os
import sys
from docx import Document
from docx.oxml.ns import qn

BASE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(BASE, "out")


def verify(name):
    path = os.path.join(OUT, name)
    d = Document(path)
    sec = d.sections[0]
    print(f"\n===== {name} =====")
    print(f"页面 {sec.page_width.pt:.0f}x{sec.page_height.pt:.0f} pt, "
          f"边距 L{sec.left_margin.pt:.0f} R{sec.right_margin.pt:.0f} "
          f"T{sec.top_margin.pt:.0f} B{sec.bottom_margin.pt:.0f}")
    print(f"段落={len(d.paragraphs)} 表格={len(d.tables)} 图片={len(d.inline_shapes)}")
    brks = 0
    for p in d.paragraphs:
        pPr = p._p.pPr
        if pPr is not None and pPr.find(qn("w:pageBreakBefore")) is not None:
            brks += 1
    print("page_break_before 段落数 =", brks)
    for i, p in enumerate(d.paragraphs):
        t = p.text.strip()
        if t:
            print(f"  P{i:02d} [{p.style.name}] {t[:70]}")
    for ti, t in enumerate(d.tables):
        print(f"  表{ti}: {len(t.rows)}行x{len(t.columns)}列 ->",
              [c.text for c in t.rows[0].cells], "|", [c.text for c in t.rows[1].cells])
    for si, s in enumerate(d.inline_shapes):
        print(f"  图{si}: {s.width.pt:.0f}x{s.height.pt:.0f} pt")

    text = "\n".join(p.text for p in d.paragraphs)
    # layout 模式为还原版面会保留页眉页脚，仅段落重排模式断言过滤
    if "editable" in name:
        assert "本地离线 PDF 转换测试文档" not in text, "页眉未被过滤"
    if "editable" in name or "auto" in name or "layout" in name:
        assert len(d.tables) == 2, "表格数量不对"
        assert len(d.inline_shapes) == 2, "图片数量不对"
        assert "数据治理概述" in text, "标题缺失"
        assert "第一章" in text
        assert brks >= 1, "缺少分页"
        assert "质量报告" in "\n".join(c.text for t in d.tables for r in t.rows for c in r.cells)
    print("  -> PASS")


if __name__ == "__main__":
    for f in (sys.argv[1:] or ["editable.docx", "layout.docx", "auto.docx", "image.docx"]):
        verify(f)
