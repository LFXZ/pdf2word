# -*- coding: utf-8 -*-
"""v1.4 回归：斜线表头真表格不得被误判成文字框，且对角线/对齐/文本完整。"""
import os
import sys
import zipfile

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, "out")
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

BODY = [
    "Web 协议—Mashup 的数据传输",
    "Mashup 存在问题",
    "数据质量的挑战",
    "安全性的挑战",
    "社会问题的挑战",
]
CELLS = [
    "拟采取的集成技术", "涉及到不同的集成层次", "将现有系统看成抽象的服务提供者",
    "对企业集成要求的符合程度", "功能组合方面能力较弱", "便于增值服务",
    "基于总线的体系结构", "可扩展性高",
    "对现有平台和系统的要求", "仅需要使用基于 Web 的 API 构建应用程序",
    "底层集成技术支持", "采用 SOA 的思想集成底层系统",
]


def slash_of(cell):
    b = cell._tc.get_or_add_tcPr().find(W + "tcBorders")
    if b is None:
        return None
    for kind in ("tl2br", "tr2bl"):
        e = b.find(W + kind)
        if e is not None:
            return kind
    return None


def check(path):
    name = os.path.basename(path)
    assert zipfile.ZipFile(path).testzip() is None, f"{name}: docx 包损坏"
    d = Document(path)
    assert len(d.tables) == 2, f"{name}: 应有 2 张表格，实际 {len(d.tables)}"

    shapes = [(len(t.rows), len(t.columns)) for t in d.tables]
    assert shapes == [(5, 3), (3, 3)], f"{name}: 表格形状错误 {shapes}"

    for i, t in enumerate(d.tables):
        head = t.cell(0, 0)
        assert slash_of(head) == "tl2br", f"{name}: 表 {i} 缺少左上-右下对角线"
        paras = [p.text for p in head.paragraphs]
        assert paras[0] == "解决方案" and paras[-1] == "考虑因素", \
            f"{name}: 表 {i} 斜线表头文字错误 {paras}"
        assert str(head.paragraphs[0].alignment).startswith("RIGHT"), \
            f"{name}: 表 {i} 上三角文字应右对齐"
        widths = [round(c.width.pt, 1) for c in t.columns]
        assert len(set(widths)) > 1, f"{name}: 表 {i} 列宽被平均分配 {widths}"
        # 逐格对齐：不应全部靠左
        aligns = [str(c.paragraphs[0].alignment).split()[0] for r in t.rows for c in r.cells]
        assert aligns.count("CENTER") + aligns.count("RIGHT") > len(aligns) // 2, \
            f"{name}: 表 {i} 单元格几乎全部靠左 {aligns}"

    text = "\n".join(p.text for p in d.paragraphs)
    tbl_text = "\n".join(c.text for t in d.tables for r in t.rows for c in r.cells)
    for s in BODY:
        assert s in text, f"{name}: 正文缺失「{s}」"
    for s in CELLS:
        assert s in tbl_text, f"{name}: 表格文字缺失「{s}」"
    assert "Mashu p" not in tbl_text, f"{name}: 单元格折行被错误插入空格"
    print(f"PASS  {name}  tables=2 shapes={shapes} slash=2 center/right OK "
          f"body={len(BODY)} cells={len(CELLS)}")


if __name__ == "__main__":
    for m in ("layout", "editable"):
        check(os.path.join(OUT, f"slash_{m}.docx"))
