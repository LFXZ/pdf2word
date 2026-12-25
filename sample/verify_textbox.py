# -*- coding: utf-8 -*-
"""验证「文字框误判表格」修复：假表格消失、文字完整、字符边框落在正确关键词上。"""
import os
import sys
import zipfile

from docx import Document
from docx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, "out")
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

KEYWORDS = [
    "3. 用例图中主要包括：", "参与者", "用例", "通讯关联", "三个元素",
    "4. UML", "描述了面向对象分析与设计的结果", "它不能指导开发人员",
    "7. UML 的结构包括了：", "基本构造块", "公共机制",
    "把这些构造块放在一起的规则",
    "9. UML 用关系把事物结合在一起", "依赖关系", "泛化关系", "变化和", "描述",
    "10. 用例之间的关系有", "数据质量", "规则定义与监控", "数据地图",
]
EXPECTED_BOXED = ["参与者", "用例", "通讯关联", "描述了面向对象分析与设计的结果",
                  "基本构造块", "公共机制", "把这些构造块放在一起的规则",
                  "依赖关系", "泛化关系"]


def bordered_runs(doc):
    out = []
    for p in doc.paragraphs:
        for r in p.runs:
            rpr = r._element.find(W + "rPr")
            if rpr is not None and rpr.find(W + "bdr") is not None:
                out.append(r.text)
    return out


def check(name, expect_tables, expect_borders):
    path = os.path.join(OUT, name)
    assert os.path.isfile(path), f"缺少 {path}"
    assert zipfile.ZipFile(path).testzip() is None, "docx 包损坏"
    d = Document(path)
    text = "\n".join(p.text for p in d.paragraphs)
    for t in d.tables:
        text += "\n" + "\n".join(c.text for row in t.rows for c in row.cells)
    missing = [k for k in KEYWORDS if k not in text]
    boxes = bordered_runs(d)
    print(f"\n===== {name} =====")
    print(f"  段落={len(d.paragraphs)} 表格={len(d.tables)} 带边框run组={len(boxes)}")
    print(f"  缺失关键文字={missing}")
    print(f"  带边框文字={boxes}")
    assert len(d.tables) == expect_tables, f"表格数应为 {expect_tables}"
    assert not missing, f"正文缺失：{missing}"
    if expect_borders:
        joined = "".join(boxes)
        expected = "".join(EXPECTED_BOXED)
        assert joined == expected, (f"带框文字与原件不符\n  期望: {expected}\n"
                                    f"  实际: {joined}")
        assert len(boxes) >= 7, f"独立文字框数量偏少：{len(boxes)}"
    else:
        assert not boxes, "关闭文字框还原后不应有字符边框"
    print("  PASS")


if __name__ == "__main__":
    check("textbox_layout.docx", 1, True)
    check("textbox_editable.docx", 1, True)
    print("\nALL TEXTBOX CHECKS PASSED")
