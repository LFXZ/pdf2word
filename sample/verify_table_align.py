# -*- coding: utf-8 -*-
"""验证表格单元格对齐 / 列宽 / 行高 / 整表位置是否按 PDF 还原。"""
import os
import sys
import zipfile

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, "out")
A = WD_ALIGN_PARAGRAPH
EXPECTED = [[A.CENTER, A.CENTER, A.CENTER],
            [A.CENTER, A.LEFT, A.RIGHT],
            [A.CENTER, A.LEFT, A.RIGHT],
            [A.CENTER, A.LEFT, A.RIGHT]]
COL_W = [110.0, 190.0, 200.0]
ROW_H = [26.0, 56.0, 56.0, 44.0]
KEYS = ["解决方案 考虑因素", "传统系统集成方案", "基于 Web2.0 的 Mashup",
        "现有平台要求", "底层集成技术", "表现层支持", "SOA", "Ajax", "数据联邦"]


def check(name, check_rows):
    path = os.path.join(OUT, name)
    assert zipfile.ZipFile(path).testzip() is None, "docx 包损坏"
    d = Document(path)
    assert len(d.tables) == 1, f"表格数应为 1，实际 {len(d.tables)}"
    t = d.tables[0]
    got = [[c.paragraphs[0].alignment for c in row.cells] for row in t.rows]
    widths = [round(col.width.pt, 1) for col in t.columns]
    text = ("\n".join(p.text for p in d.paragraphs) + "\n"
            + "\n".join(c.text for row in t.rows for c in row.cells))
    missing = [k for k in KEYS if k not in text]
    print(f"\n===== {name} =====")
    print("  对齐:", [[str(a).split(" ")[0] for a in r] for r in got])
    print("  列宽:", widths, "整表:", t.alignment, "autofit:", t.autofit)
    print("  行高:", [round(r.height.pt, 1) if r.height else None for r in t.rows])
    print("  缺失文字:", missing)
    assert got == EXPECTED, f"单元格对齐不符\n期望 {EXPECTED}\n实际 {got}"
    assert widths == COL_W, f"列宽不符，期望 {COL_W}"
    assert t.alignment == WD_TABLE_ALIGNMENT.CENTER, "整表应居中"
    assert not missing, f"文字缺失：{missing}"
    ind = t._tbl.tblPr.find(qn("w:tblInd"))
    assert ind is None, "居中表格不应设 tblInd"
    if check_rows:
        assert all(r.height_rule is not None and "AT_LEAST" in str(r.height_rule)
                   for r in t.rows), "行高应为 AT_LEAST（避免长文本溢出重叠）"
        assert all(r.height and r.height.pt >= ROW_H[i] - 0.5
                   for i, r in enumerate(t.rows)), "行高小于 PDF 原高度"
    print("  PASS")


if __name__ == "__main__":
    check("table_align_layout.docx", True)
    check("table_align_editable.docx", False)
    print("\nALL TABLE ALIGN CHECKS PASSED")
