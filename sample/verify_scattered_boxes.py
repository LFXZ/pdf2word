# -*- coding: utf-8 -*-
"""v1.5 回归：文字框（分离 / 共边 / 跨行大网格）不得被识别成表格，
且每个框都要精确还原成一个独立的 Word 字符边框。

用法: python verify_scattered_boxes.py [输出目录]
"""
import os
import sys
import zipfile

from docx import Document
from docx.oxml.ns import qn

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
HERE = os.path.dirname(os.path.abspath(__file__))
OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, "out")

EXPECTED_BOXES = [
    "面向数据流的", "面向数据结构的", "面向对象",
    "参与者", "用例", "通讯关联",
    "描述了面向对象分析与设计的结果",
    "基本构造块", "公共机制", "规则",
    "依赖关系", "泛化关系",
]
EXPECTED_TEXT = [
    "结构化开发方法是一种", "开发方法。", "用例图中主要包括", "三个元素",
    "它不能指导开发", "传统的程序流程图", "UML 的结构包括了", "UML 用关系",
    "描述特殊元素可替换一般元素",
]
REAL_TABLE_HEAD = ["能力域", "关键活动", "交付物"]
SAMPLES = ("scattered_boxes_demo", "grid_boxes_demo", "biggrid_boxes_demo")
MODES = ("layout", "editable")


def bordered_runs(doc):
    out = []
    for p in doc.paragraphs:
        for r in p.runs:
            rpr = r._element.find(W + "rPr")
            if rpr is not None and rpr.find(W + "bdr") is not None:
                out.append(r.text.strip())
    return out


def check(path):
    with zipfile.ZipFile(path) as z:
        assert z.testzip() is None, f"zip 损坏: {path}"
    d = Document(path)
    assert len(d.tables) == 1, f"{path}: 表格数应为 1（仅真表格），实际 {len(d.tables)}"

    head = [c.text for c in d.tables[0].rows[0].cells]
    for word in REAL_TABLE_HEAD:
        assert word in head, f"{path}: 真表格表头缺失 {word}，实际 {head}"

    runs = bordered_runs(d)
    assert len(runs) == len(EXPECTED_BOXES), \
        f"{path}: 文字框应为 {len(EXPECTED_BOXES)} 个独立边框，实际 {len(runs)}: {runs}"
    missing = [w for w in EXPECTED_BOXES if w not in runs]
    extra = [w for w in runs if w not in EXPECTED_BOXES]
    assert not missing and not extra, f"{path}: 框文字不符 缺失={missing} 多余={extra}"

    full = "".join(p.text for p in d.paragraphs)
    lost = [s for s in EXPECTED_TEXT if s not in full]
    assert not lost, f"{path}: 正文碎片/缺失 {lost}"

    name = os.path.basename(path)
    print(f"  PASS {name:<40} 表格=1 独立边框={len(runs)} 正文完整")
    return True


def main():
    n = 0
    for pdf in SAMPLES:
        for mode in MODES:
            path = os.path.join(OUT, f"{pdf}_{mode}.docx")
            assert os.path.exists(path), f"缺少输出: {path}"
            check(path)
            n += 1
    print(f"[PASS] 文字框修复回归：{n} 个 docx 全部通过（{OUT}）")


if __name__ == "__main__":
    main()
