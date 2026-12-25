# -*- coding: utf-8 -*-
"""
pdf2word 转换引擎 — 完全本地离线，零网络调用。

依赖（均已随 conda cdga 环境提供）：PyMuPDF(fitz)、python-docx、Pillow(可选兜底)。

四种转换模式
  layout   : 按 PDF 原坐标逐行精确重建（字号/行距/缩进/对齐/位置），可编辑且样式最贴近原件
  editable : 重建段落/标题/表格/图片，阅读与二次编辑体验最好
  image    : 每页渲染为高清图片按页嵌入，视觉 100% 保真但不可编辑（扫描件也可用，无需 OCR）
  auto     : 有文字层 -> layout（样式一致）；无文字层 -> image

矢量线框处理：PDF 里「给几个关键词套小矩形框」常被 find_tables 误并成网格表格，
本引擎会识别并剔除这类假表格，把文字按原位置还原，并转成 Word 字符边框。
覆盖三种误判形态：分离小框并成单行网格、共边小框并成单行网格、
散落十几行的框被贯通线拼成大网格表（正文被切成碎片塞进单元格）。
判据 = 「表格嵌在句子中间（同排左右还有正文）」+「正文跨列/穿出边界」
       +「网格不完整」+「独立小框」；真表格由「完整网格 + 多行 + 高填充率」保护，
       因此「每个单元格一个矩形」画的表格不会被误杀。
矩形重建要求竖线端点与框上下边吻合，避免贯通长线凭空拼出网格格子误套边框，
同时仍兼容用 4 条独立直线画出的文字框。

Word 导出的 PDF（Acrobat PDFMaker）专用兼容：字符边框不是描边矩形也不是直线，
而是 8~12 个 0.8pt 的「黑色实心细矩形」拼成的一条框（4 角块 + 上下水平条 +
左右垂直条）。旧版把 fill 非白的 drawing 一律跳过，导致这类 PDF 一个框都识别不到，
真表格还会因缺少贯通网格线被误杀。现在把细条还原成线段参与拼框，
大实心色块仍视为底纹/装饰。Symbol/Wingdings 私有区项目符号（如 \uf06c）
统一替换成 Word 可显示的 ● 等 Unicode 字符，并同步到逐字符 bbox。

真实表格：逐格按 PDF 文字与单元格边框的左右间隙还原 左/居中/右 对齐，
列宽、行高取原始坐标，整表水平位置按页面边距还原；行高用 AT_LEAST 避免长文本重叠。
带对角线的表头单元格（如「解决方案 / 考虑因素」）用 w:tcBorders/tl2br 还原斜线，
并把两段文字分别右对齐 / 左对齐。浅灰/浅黄填充矩形还原成 Word 单元格或字符底纹。

水印与页眉：pdf-lib 一类工具加的水印常是「旋转 -45°、26pt、每页平铺 9 次」的
纯文字层，旧版会当正文输出成满页黑字，还会污染 find_tables().extract() 的单元格内容。
现在按「非水平 + 同签名跨页重复」自动识别并剔除，表格单元格改用 rawdict 逐字符
按内容流顺序重建；页眉页脚按「跨页重复文本 + 纯数字页码」判定，不再只靠 y 坐标，
避免放宽阈值后误删靠近页顶的正文标题。image 模式为逐像素渲染，水印必然保留。

可作为模块调用：
    from converter import convert_pdf, Options
    convert_pdf("a.pdf", "a.docx", Options(mode="auto"))
也可作为命令行使用：
    python converter.py a.pdf b.pdf -o outdir --mode auto
"""
from __future__ import annotations

import argparse
import contextlib
import io
import os
import re
import statistics
import sys
import time
import warnings
from collections import Counter
from dataclasses import dataclass, field
from typing import Callable, Iterable

import fitz  # PyMuPDF
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

__version__ = "1.8.0"

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


# ----------------------------------------------------------------------------
# 配置
# ----------------------------------------------------------------------------
@dataclass
class Options:
    mode: str = "auto"                 # auto | layout | editable | image
    dpi: int = 150                    # image 模式渲染精度
    exact_style: bool = True          # 精确还原字号/行距/缩进/对齐（layout 恒开启）
    layout_keep_hf: bool = True       # layout 模式保留页眉页脚（样式一致优先）
    keep_page_breaks: bool = True     # 按 PDF 页插入分页符
    drop_header_footer: bool = True   # 过滤页眉页脚
    detect_tables: bool = True        # 识别线条表格
    filter_false_tables: bool = True  # 过滤「几个文字框被误并成网格」的假表格
    keep_text_boxes: bool = True      # 把 PDF 文字框还原成 Word 字符边框
    keep_images: bool = True          # 提取内嵌图片
    drop_watermark: bool = True       # 过滤旋转/跨页重复的水印文字
    keep_shading: bool = True         # 还原浅色底纹（单元格/字符底纹）
    columns: str = "auto"             # auto | 1 | 2  阅读顺序（双栏检测）
    password: str = ""                # 加密 PDF 口令
    header_ratio: float = 0.080       # 页眉区域上界（页高占比）
    footer_ratio: float = 0.920       # 页脚区域下界（页高占比）
    image_min_pt: float = 18.0        # 忽略小于此宽度的装饰图
    watermark_sigs: set = field(default_factory=set, repr=False, compare=False)
    header_texts: set = field(default_factory=set, repr=False, compare=False)
    log: Callable[[str], None] | None = field(default=None, repr=False)
    progress: Callable[[int, int, str], None] | None = field(default=None, repr=False)
    cancel: Callable[[], bool] | None = field(default=None, repr=False)

    def emit(self, msg: str) -> None:
        (self.log or (lambda m: print(m, flush=True)))(msg)

    def check_cancel(self) -> None:
        if self.cancel and self.cancel():
            raise InterruptedError("用户取消转换")

    def tick(self, cur: int, total: int, msg: str = "") -> None:
        if self.progress:
            self.progress(cur, total, msg)


@dataclass
class Result:
    source: str
    output: str = ""
    mode: str = ""
    pages: int = 0
    paragraphs: int = 0
    tables: int = 0
    images: int = 0
    chars: int = 0
    seconds: float = 0.0
    ok: bool = False
    error: str = ""

    def summary(self) -> str:
        if not self.ok:
            return f"[失败] {os.path.basename(self.source)}  {self.error}"
        return (f"[完成] {os.path.basename(self.source)} -> {os.path.basename(self.output)}  "
                f"模式={self.mode} 页={self.pages} 段={self.paragraphs} "
                f"表={self.tables} 图={self.images} 耗时={self.seconds:.1f}s")


# ----------------------------------------------------------------------------
# 工具函数
# ----------------------------------------------------------------------------
_CJK_RANGES = ((0x3000, 0x303F), (0x3400, 0x4DBF), (0x4E00, 0x9FFF),
               (0xF900, 0xFAFF), (0xFF00, 0xFFEF), (0x2000, 0x206F))


def _is_cjk(ch: str) -> bool:
    o = ord(ch)
    return any(a <= o <= b for a, b in _CJK_RANGES)


def _join_sep(prev: str, nxt: str) -> str | None:
    """返回行间连接串；None 表示需要删掉行尾连字符后直接拼接。"""
    p, n = prev.rstrip(), nxt.lstrip()
    if not p or not n:
        return " "
    if p.endswith("-") and len(p) > 1 and p[-2].isalpha():
        return None
    a, b = p[-1], n[0]
    if a.isascii() and a.isalnum() and _is_cjk(b):
        return " "
    if a.isascii() and a.isalnum() and b.isascii() and b.isalnum():
        return " "
    return ""


def _clean_font(name: str) -> tuple[str, str]:
    """PDF 字体名 -> (西文字体, 中文字体)"""
    n = re.sub(r"^[A-Z]{6}\+", "", name or "")
    n = re.sub(r"[-,_](Bold|Italic|Regular|Light|Medium|Heavy|PS|MT|Std|Pro).*$", "", n,
               flags=re.I).strip()
    low = n.lower().replace(" ", "")
    table = {
        "simsun": ("Times New Roman", "宋体"), "song": ("Times New Roman", "宋体"),
        "simhei": ("Arial", "黑体"), "heiti": ("Arial", "黑体"),
        "microsoftyahei": ("Arial", "微软雅黑"), "yahei": ("Arial", "微软雅黑"),
        "kaiti": ("Times New Roman", "楷体"), "fangsong": ("Times New Roman", "仿宋"),
        "timesnewroman": ("Times New Roman", "宋体"), "times": ("Times New Roman", "宋体"),
        "arial": ("Arial", "微软雅黑"), "helvetica": ("Arial", "微软雅黑"),
        "calibri": ("Calibri", "微软雅黑"), "courier": ("Courier New", "宋体"),
    }
    for k, v in table.items():
        if k in low:
            return v
    return ("Times New Roman", "宋体")


def _set_run_font(run, latin: str | None = None, eastasia: str | None = None) -> None:
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        from docx.oxml import OxmlElement
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    if latin:
        rfonts.set(qn("w:ascii"), latin)
        rfonts.set(qn("w:hAnsi"), latin)
    if eastasia:
        rfonts.set(qn("w:eastAsia"), eastasia)


def _color(v: int) -> RGBColor:
    return RGBColor((v >> 16) & 255, (v >> 8) & 255, v & 255)


def _rect(b) -> fitz.Rect:
    return fitz.Rect(b) if not isinstance(b, fitz.Rect) else b


def _overlap(a: fitz.Rect, b: fitz.Rect) -> float:
    r = a & b
    if r.is_empty or a.is_empty:
        return 0.0
    return r.get_area() / a.get_area()


def _safe_image(data: bytes) -> io.BytesIO:
    """统一转成 RGB PNG，规避 CMYK/特殊格式导致 docx 无法嵌入。"""
    try:
        from PIL import Image
        im = Image.open(io.BytesIO(data))
        if im.mode not in ("RGB", "RGBA", "L"):
            im = im.convert("RGB")
        buf = io.BytesIO()
        im.save(buf, format="PNG")
        buf.seek(0)
        return buf
    except Exception:
        return io.BytesIO(data)


def _clamp(v: float, lo: float, hi: float) -> float:
    return max(lo, min(hi, v))


# ----------------------------------------------------------------------------
# 样式统计
# ----------------------------------------------------------------------------
def _base_font_size(doc: fitz.Document) -> float:
    """按字符数加权统计全文档正文字号。"""
    counter: Counter = Counter()
    for i, page in enumerate(doc):
        if i >= 20:
            break
        for b in page.get_text("dict")["blocks"]:
            if b.get("type") != 0:
                continue
            for ln in b.get("lines", []):
                for s in ln.get("spans", []):
                    counter[round(s.get("size", 10), 1)] += len(s.get("text", ""))
    return float(counter.most_common(1)[0][0]) if counter else 10.5


def _heading_level(size: float, base: float, text: str) -> int | None:
    r = size / max(base, 1e-6)
    if r >= 1.75:
        return 1
    if r >= 1.40:
        return 2
    if r >= 1.18:
        return 3
    if re.match(r"^\s*(第[一二三四五六七八九十百零〇\d]+[章节篇部]|\d+(\.\d+){0,3}[\s、.])", text) \
            and r >= 1.02:
        return 3
    return None


# ----------------------------------------------------------------------------
# 版面元素
# ----------------------------------------------------------------------------
def _detect_split(blocks: list[dict], page_w: float, columns: str) -> float | None:
    """保守的双栏检测，返回分栏 x 坐标；None 表示单栏。"""
    if columns == "1":
        return None
    if columns == "2":
        return page_w / 2
    centers = []
    for b in blocks:
        if b.get("type") != 0:
            continue
        r = _rect(b["bbox"])
        if r.width < 5 or r.width > page_w * 0.75:
            continue
        centers.append((r.x0 + r.x1) / 2)
    if len(centers) < 8:
        return None
    lo, hi = min(centers), max(centers)
    best, best_score = None, float("inf")
    for cut in range(int(lo + page_w * 0.15), int(hi - page_w * 0.15), 4):
        left = [c for c in centers if c < cut]
        right = [c for c in centers if c >= cut]
        if len(left) < 3 or len(right) < 3:
            continue
        ml, mr = sum(left) / len(left), sum(right) / len(right)
        if mr - ml < page_w * 0.25:
            continue
        score = (sum((c - ml) ** 2 for c in left) + sum((c - mr) ** 2 for c in right)) / len(centers)
        if score < best_score:
            best, best_score = float(cut), score
    if best is None:
        return None
    # 明显跨过分割线的块太多 -> 不是双栏
    cross = sum(1 for b in blocks if b.get("type") == 0
                and _rect(b["bbox"]).x0 < best < _rect(b["bbox"]).x1)
    if cross > max(2, len(centers) * 0.15):
        return None
    return best


def _block_style(block: dict) -> dict:
    spans = [s for ln in block.get("lines", []) for s in ln.get("spans", [])]
    if not spans:
        return {"size": 10.5, "font": "", "flags": 0, "color": 0}
    w = Counter()
    fw = Counter()
    cw = Counter()
    for s in spans:
        t = s.get("text", "")
        w[round(s.get("size", 10.5), 1)] += len(t)
        fw[s.get("font", "")] += len(t)
        cw[s.get("color", 0)] += len(t)
    return {
        "size": float(w.most_common(1)[0][0]),
        "font": fw.most_common(1)[0][0],
        "flags": spans[0].get("flags", 0),
        "color": cw.most_common(1)[0][0],
    }


def _block_text(block: dict) -> str:
    out = []
    prev = ""
    for i, ln in enumerate(block.get("lines", [])):
        spans = sorted(ln.get("spans", []), key=lambda s: s["bbox"][0])
        cur = "".join(s.get("text", "") for s in spans)
        if i > 0:
            sep = _join_sep(prev, cur)
            if sep is None:
                if out:
                    out[-1] = out[-1][:-1]
            elif sep:
                out.append(sep)
        out.append(cur)
        prev = cur
    return "".join(out).strip()


def _cell_needs_space(a: str, b: str) -> bool:
    """单元格内换行的两侧是否需要补空格（折行断词不补，词组分行补）。"""
    def cjk(ch):
        return "\u2e80" <= ch <= "\u9fff" or ch in "，。、；：？！（）《》「」"

    if cjk(a) and cjk(b):
        return False                      # 中文段落里的真实换行，直接相连
    if cjk(a) or cjk(b):
        return a.isascii() or b.isascii()  # 中英交界：PDF 折行会吞掉空格，补回来
    return not (a.isalnum() and b.isalnum())  # Mashu\np 是断词，不能插空格


def _clean_cell_text(c) -> str:
    """extract() 的 \n 多是折行；直接去掉会把 Mashup 拆成「Mashu p」。"""
    if c is None:
        return ""
    s = str(c)
    out: list[str] = []
    i = 0
    while i < len(s):
        ch = s[i]
        if ch not in "\r\n":
            out.append(ch)
            i += 1
            continue
        j = i
        while j < len(s) and s[j] in "\r\n":
            j += 1
        nxt = s[j] if j < len(s) else ""
        prev = out[-1] if out else ""
        if prev and nxt and _cell_needs_space(prev, nxt) and not prev.isspace():
            out.append(" ")
        i = j
    return "".join(out).strip()


def _table_cells(table, *, with_keep: bool = False):
    """表格文本矩阵；with_keep=True 时一并返回保留下来的原始列索引。"""
    try:
        rows = table.extract() or []
    except Exception:
        rows = []
    clean = [[_clean_cell_text(c) for c in row] for row in rows]
    while clean and not any(clean[-1]):
        clean.pop()
    if not clean:
        return ([], []) if with_keep else []
    ncol = max(len(r) for r in clean)
    clean = [r + [""] * (ncol - len(r)) for r in clean]
    keep = [i for i in range(ncol) if any(r[i] for r in clean)]
    res = [[r[i] for i in keep] for r in clean]
    return (res, keep) if with_keep else res


def _table_cells_from_chars(table, cells, keep, page, wm_sigs):
    """按 PDF 内容流逐字符重建单元格文本，剔除水印字符。

    find_tables().extract() 直接从页面内容取字，会把旋转水印的字混进格子
    （例：'权 产 A B C 识 5 2 0 知'），且无法修改它读取的数据源。
    rawdict 的 chars 按内容流顺序输出 = 原始书写顺序，水印行用签名剔除；
    再按逐字符 bbox 归入单元格，顺序与正文一致（比按 span 的 (y,x) 排序可靠）。
    """
    nrow = len(cells)
    ncol = len(cells[0]) if cells else 0
    if not nrow or not ncol:
        return cells
    try:
        raw = page.get_text("rawdict")["blocks"]
    except Exception:
        return cells
    seq = []
    for b in raw:
        if b.get("type") != 0:
            continue
        for ln in b.get("lines", []):
            dr = tuple(round(float(v), 2) for v in ln.get("dir", (1, 0)))
            is_wm = bool(wm_sigs) and any(
                (dr[0], dr[1], s.get("font", ""),
                 round(float(s.get("size", 0)), 1)) in wm_sigs
                for s in ln.get("spans", []))
            for s in ln.get("spans", []):
                for ch in s.get("chars", []):
                    c = ch.get("c", "")
                    if c:
                        seq.append((_normalize_text(c), _rect(ch["bbox"]), is_wm))
    if not seq:
        return cells
    out = [row[:] for row in cells]
    for ri, row in enumerate(table.rows):
        if ri >= nrow:
            break
        for k, cb in enumerate(row.cells or []):
            if k not in keep or not cb:
                continue
            ci = keep.index(k)
            if ci >= ncol:
                continue
            cr = _rect(cb)
            buf = []
            for c, r, wm in seq:
                if wm:
                    continue
                cx, cy = (r.x0 + r.x1) / 2, (r.y0 + r.y1) / 2
                if (cr.x0 - 1.5 <= cx <= cr.x1 + 1.5
                        and cr.y0 - 2 <= cy <= cr.y1 + 2):
                    buf.append(c)
            new = "".join(buf).strip()
            if new:
                out[ri][ci] = new
            else:
                # 空单元格：原 extract 若非空，多半只剩水印字，清成空
                old = cells[ri][ci] or ""
                if old and wm_sigs:
                    out[ri][ci] = ""
    return out


def _table_geometry(table, cells, keep, src_blocks, page, tb,
                    page_shades: list | None = None):
    """按 PDF 单元格坐标还原：每格水平对齐、真实列宽/行高、整表水平位置。

    判对齐：对每格内每条文本行算 lgap/(lgap+rgap)，取中位数。
      居中≈0.5，左对齐≈0，右对齐≈1；逐行统计可避免多行左对齐被误判为居中。
    """
    nrow = len(cells)
    ncol = len(cells[0]) if cells else 0
    fallback = {"aligns": [[WD_ALIGN_PARAGRAPH.LEFT] * ncol for _ in range(nrow)],
                "col_widths": [tb.width / max(ncol, 1)] * ncol,
                "row_heights": [tb.height / max(nrow, 1)] * nrow,
                "table_align": WD_TABLE_ALIGNMENT.LEFT,
                "shades": [[None] * ncol for _ in range(nrow)],
                "indent_pt": tb.x0, "total_height": tb.height}
    if not nrow or not ncol:
        return fallback
    try:
        grid = []
        for row in table.rows:
            cb = row.cells or []
            grid.append([_rect(cb[i]) if i < len(cb) and cb[i] else None
                         for i in range(len(cb))])
        if len(grid) < nrow or len(keep) != ncol or not grid[0]:
            return fallback
        boxes = [[grid[r][k] if k < len(grid[r]) else None for k in keep]
                 for r in range(nrow)]
        # 单元格底色：PDF 用浅灰/浅黄填充矩形画表头与强调行
        shades = [[None] * ncol for _ in range(nrow)]
        for r in range(nrow):
            for c in range(ncol):
                cb = boxes[r][c]
                if cb and page_shades:
                    for sr, hexv in page_shades:
                        if _overlap(cb, sr) > 0.55:
                            shades[r][c] = hexv
                            break
        # 用 span 级 bbox：同一行上相邻单元格的文字常被 PyMuPDF 合并进一条
        # line，若按 line 求间隙会把整行当一个矩形，导致每格都判成靠左。
        lines = [_rect(s["bbox"]) for b in src_blocks if b.get("type") == 0
                 for ln in b.get("lines", [])
                 for s in ln.get("spans", [])
                 if s.get("text", "").strip()]

        aligns = []
        for r in range(nrow):
            row_align = []
            for c in range(ncol):
                cb = boxes[r][c]
                al = WD_ALIGN_PARAGRAPH.LEFT
                if cb:
                    ratios, gaps = [], []
                    for l in lines:
                        inter = l & cb
                        if inter.is_empty or inter.get_area() / max(l.get_area(), 1) < 0.5:
                            continue
                        lg, rg = l.x0 - cb.x0, cb.x1 - l.x1
                        if lg < -2 or rg < -2:
                            continue
                        if lg + rg > 0.01:
                            ratios.append(lg / (lg + rg))
                            gaps.append(max(lg, rg))
                    if ratios:
                        m, g = statistics.median(ratios), max(gaps)
                        # 居中只要求左右对称；文字占满列宽时两侧间隙可能只有几 pt，
                        # 再加「间隙阈值」会把居中的表头误判成左对齐。
                        if 0.38 <= m <= 0.62:
                            al = WD_ALIGN_PARAGRAPH.CENTER
                        elif g > 12 and m > 0.72:
                            al = WD_ALIGN_PARAGRAPH.RIGHT
                row_align.append(al)
            aligns.append(row_align)

        col_widths = [boxes[0][c].width if boxes[0][c] else tb.width / ncol
                      for c in range(ncol)]
        row_heights = [(boxes[r][0].height if boxes[r][0] else tb.height / nrow)
                       for r in range(nrow)]
        # 估算 Word 折行后的最小行高：固定行高会把长文本挤出格子造成重叠
        for r in range(nrow):
            need = 0.0
            for c in range(ncol):
                txt = cells[r][c] or ""
                per = max(2, int((col_widths[c] - 8) / 10.5))
                nlines = max(1, -(-len(txt) // per))
                need = max(need, nlines * 10.5 * 1.35 + 4)
            row_heights[r] = max(row_heights[r], need)
        pw = page.rect.width
        lg, rg = tb.x0, pw - tb.x1
        if lg > 15 and abs(lg - rg) < 0.1 * pw and lg > rg * 0.6:
            talign = WD_TABLE_ALIGNMENT.CENTER
        elif rg < lg * 0.35:
            talign = WD_TABLE_ALIGNMENT.RIGHT
        else:
            talign = WD_TABLE_ALIGNMENT.LEFT
        return {"aligns": aligns, "col_widths": col_widths,
                "row_heights": row_heights, "table_align": talign,
                "shades": shades,
                "indent_pt": tb.x0, "total_height": sum(row_heights)}
    except Exception:
        return fallback


# ----------------------------------------------------------------------------
# 矢量线框 / 「文字框」识别
#
# 真实表格 = 贯通的横竖网格线 + 每格文字独立成行。
# 装饰性文字框 = 若干彼此分离的小矩形，套在句子中间的关键词外面；
# find_tables() 常把同一行上几个对齐的小框误合并成一张网格表，
# 把正文切碎塞进单元格。下面用「正文行穿出网格」+「线框不贯通」双条件识别。
# ----------------------------------------------------------------------------
def _add_segment(hs: list, vs: list, p1, p2) -> None:
    x0, y0, x1, y1 = float(p1[0]), float(p1[1]), float(p2[0]), float(p2[1])
    if abs(y0 - y1) <= 0.6 and abs(x0 - x1) > 0.5:
        hs.append((y0, min(x0, x1), max(x0, x1)))
    elif abs(x0 - x1) <= 0.6 and abs(y0 - y1) > 0.5:
        vs.append((x0, min(y0, y1), max(y0, y1)))


def _has_vertical(vlines: list, x: float, y0: float, y1: float,
                  tol: float = 2.5) -> bool:
    """竖线端点必须与候选框上下边吻合。

    只要求「覆盖」会让一条贯通整页的长竖线与任意两条水平短线拼出无数
    「网格格子」，这些格子并非真实的文字框，会把正文误套上边框。
    4 条独立直线画的文字框端点本就精确，因此不受影响。
    """
    return any(abs(vx - x) <= tol and abs(a - y0) <= tol and abs(b - y1) <= tol
               for vx, a, b in vlines)


def _add_bar(hs: list, vs: list, r: fitz.Rect) -> None:
    """Word 导出的字符边框常是「若干 0.8pt 实心细矩形拼成的一条框」。

    Acrobat PDFMaker 把字符边框输出成 8~12 个 type='f' 的黑色细条
    （4 个角块 + 上下水平条 + 左右垂直条），既不是描边矩形也不是直线。
    把水平细条/垂直细条还原成线段交给 _rects_from_lines 拼框；
    角块（宽高都 ≈0.8pt）只是连接点，忽略。
    """
    if r.width > r.height * 2:
        hs.append(((r.y0 + r.y1) / 2, r.x0, r.x1))
    elif r.height > r.width * 2:
        vs.append(((r.x0 + r.x1) / 2, r.y0, r.y1))


_PRIVATE_SYMBOLS = {
    0xF06C: "●",    # Wingdings 实心圆项目符号
    0xF0B7: "●",    # Symbol 实心圆
    0xF0A7: "▪",
    0xF0A8: "➢",
    0xF0D8: "√",
    0xF0FC: "✔",
    0xF0E0: "→",
}


def _normalize_text(t: str) -> str:
    """把 Symbol/Wingdings 私有区字符换成 Word 能正常显示的 Unicode 符号。

    PDF 里的 \uf06c 等项目符号属于 PUA，直接写进 docx 会显示成空白/豆腐块。
    替换严格保持 1:1 字符长度，以免破坏逐字符 bbox 的对齐。
    """
    if not t:
        return t
    out = []
    for ch in t:
        o = ord(ch)
        if 0xE000 <= o <= 0xF8FF:
            out.append(_PRIVATE_SYMBOLS.get(o, "·"))
        else:
            out.append(ch)
    return "".join(out)


def _normalize_blocks(blocks: list[dict]) -> None:
    for b in blocks:
        if b.get("type") != 0:
            continue
        for ln in b.get("lines", []):
            for s in ln.get("spans", []):
                if s.get("text"):
                    s["text"] = _normalize_text(s["text"])


# ----------------------------------------------------------------------------
# 水印 / 浅色底纹
#
# pdf-lib/Word 导出的水印常是「旋转 -45°、大字号、每页重复平铺」的纯文字层，
# 转换时会被当成正文输出成满页黑字，且大 bbox 会破坏 layout 模式的坐标定位。
# 这里按「非水平 + 同签名跨页重复」自动识别，不依赖具体水印文案。
# ----------------------------------------------------------------------------
def _watermark_signatures(pdf: fitz.Document) -> set[tuple]:
    """返回水印行签名集合 (dir_x, dir_y, font, size)。"""
    per_page: list[Counter] = []
    for page in pdf:
        c: Counter = Counter()
        for b in page.get_text("dict")["blocks"]:
            if b.get("type") != 0:
                continue
            for ln in b.get("lines", []):
                dr = tuple(round(float(v), 2) for v in ln.get("dir", (1, 0)))
                if abs(dr[1]) < 0.15:          # 只认倾斜/竖排文字
                    continue
                for s in ln.get("spans", []):
                    if not s.get("text", "").strip():
                        continue
                    c[(dr[0], dr[1], s.get("font", ""),
                       round(float(s.get("size", 0)), 1))] += 1
        per_page.append(c)
    n = max(1, len(per_page))
    allsig: set = set().union(*per_page) if per_page else set()
    out = set()
    for sig in allsig:
        pages = sum(1 for c in per_page if c.get(sig, 0) >= 2)
        if pages >= max(3, int(n * 0.2)):     # 覆盖 ≥20% 页且每页重复
            out.add(sig)
    return out


def _header_footer_texts(pdf: fitz.Document) -> set[str]:
    """找出跨页重复出现在页顶/页底的短文本，作为真正的页眉页脚。

    只按 y 坐标过滤会把靠近页顶的正文标题也删掉（放宽阈值后尤其明显）；
    页眉的本质特征是「每页基本相同」，页码则是纯数字。
    """
    n = len(pdf)
    c: Counter = Counter()
    for page in pdf:
        ph = page.rect.height
        seen = set()
        for b in page.get_text("dict")["blocks"]:
            if b.get("type") != 0:
                continue
            r = _rect(b["bbox"])
            if r.y1 < ph * 0.12 or r.y0 > ph * 0.88:
                t = re.sub(r"\s+", "", _block_text(b)).strip()
                if 1 <= len(t) <= 120:
                    seen.add(t)
        for t in seen:
            c[t] += 1
    return {t for t, k in c.items() if k >= max(2, int(n * 0.3))}


def _is_header_footer(text: str, header_texts: set) -> bool:
    t = re.sub(r"\s+", "", text or "").strip()
    if not t or t.isdigit():
        return True
    return t in header_texts


def _drop_watermarks(blocks: list[dict], sigs: set) -> int:
    """删除匹配水印签名的整行，重算 block bbox；返回删除行数。"""
    if not sigs:
        return 0
    n = 0
    for b in blocks:
        if b.get("type") != 0:
            continue
        keep = []
        for ln in b.get("lines", []):
            dr = tuple(round(float(v), 2) for v in ln.get("dir", (1, 0)))
            hit = any((dr[0], dr[1], s.get("font", ""),
                       round(float(s.get("size", 0)), 1)) in sigs
                      for s in ln.get("spans", []))
            if hit:
                n += 1
            else:
                keep.append(ln)
        b["lines"] = keep
        if keep:
            b["bbox"] = (min(l["bbox"][0] for l in keep),
                         min(l["bbox"][1] for l in keep),
                         max(l["bbox"][2] for l in keep),
                         max(l["bbox"][3] for l in keep))
    blocks[:] = [b for b in blocks if b.get("type") != 0 or b.get("lines")]
    return n


def _shading_rects(page: fitz.Page) -> list[tuple]:
    """浅色填充矩形 → (rect, RRGGBB)。忽略细条(边框)、纯白与深色块。"""
    out = []
    for g in page.get_drawings():
        f = g.get("fill")
        if not f or min(f) < 0.72 or max(f) > 0.995:
            continue
        try:
            hexv = "".join("%02X" % max(0, min(255, round(v * 255)))
                           for v in f[:3])
        except Exception:
            continue
        for it in g.get("items", []):
            if it[0] != "re":
                continue
            r = _rect(it[1])
            if min(r.width, r.height) <= 2.0:
                continue
            out.append((r, hexv))
    return out


def _shade_for(r: fitz.Rect, shades: list) -> str | None:
    for sr, hexv in shades:
        if _overlap(r, sr) > 0.45:
            return hexv
    return None


def _set_cell_shading(cell, hexv: str) -> None:
    from docx.oxml import OxmlElement
    tcPr = cell._tc.get_or_add_tcPr()
    old = tcPr.find(qn("w:shd"))
    if old is not None:
        tcPr.remove(old)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexv)
    tcPr.append(shd)


def _set_run_shading(run, hexv: str) -> None:
    from docx.oxml import OxmlElement
    rpr = run._element.get_or_add_rPr()
    old = rpr.find(qn("w:shd"))
    if old is not None:
        rpr.remove(old)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexv)
    rpr.append(shd)


def _rects_from_lines(hs: list, vs: list) -> list:
    """把 4 条独立直线拼成的小矩形也纳入候选（不少 PDF 的文字框是这样画的）。"""
    by_edge: dict = {}
    for y, a, b in hs:
        if 8 <= b - a <= 520:
            by_edge.setdefault((round(a), round(b)), []).append(y)
    vlines = [(x, a, b) for x, a, b in vs if b - a >= 4]
    out: list = []
    for (xa, xb), ys in by_edge.items():
        sy = sorted(ys)
        if len(sy) < 2 or len(sy) > 24:
            continue
        for i, ya in enumerate(sy):
            for yb in sy[i + 1:]:
                if not (6 <= yb - ya <= 60):
                    continue
                if (_has_vertical(vlines, xa, ya, yb)
                        and _has_vertical(vlines, xb, ya, yb)):
                    out.append(fitz.Rect(xa, ya, xb, yb))
    return out


def _draw_segments(page: fitz.Page) -> tuple[list, list, list]:
    """把页面矢量图形归一化为 (水平线, 垂直线, 矩形)。"""
    hs: list = []
    vs: list = []
    rects: list = []
    try:
        drawings = page.get_drawings()
    except Exception:
        return hs, vs, rects
    for d in drawings:
        fill = d.get("fill")
        # type='f' = 纯填充路径；这类细矩形是「用填充画出来的边框线」，
        # 大实心块则是底纹/装饰。旧版把 fill 非白的 drawing 一律跳过，
        # 导致 Word 导出的字符边框一个都识别不到。
        solid_fill = fill is not None and d.get("type") == "f"
        for it in d.get("items", []):
            try:
                tag = it[0]
                if tag == "l":
                    _add_segment(hs, vs, it[1], it[2])
                elif tag == "re":
                    r = _rect(it[1])
                    if r.is_empty:
                        continue
                    if solid_fill:
                        if min(r.width, r.height) <= 1.6:
                            _add_bar(hs, vs, r)
                        continue
                    rects.append(r)
                    _add_segment(hs, vs, (r.x0, r.y0), (r.x1, r.y0))
                    _add_segment(hs, vs, (r.x0, r.y1), (r.x1, r.y1))
                    _add_segment(hs, vs, (r.x0, r.y0), (r.x0, r.y1))
                    _add_segment(hs, vs, (r.x1, r.y0), (r.x1, r.y1))
                elif tag == "qu":
                    q = it[1]
                    pts = (q.ul, q.ur, q.lr, q.ll)
                    for i in range(4):
                        _add_segment(hs, vs, pts[i], pts[(i + 1) % 4])
            except Exception:
                continue
    rects = _dedup_boxes(rects + _rects_from_lines(hs, vs))
    return hs, vs, rects


def _diagonal_segments(page: fitz.Page) -> list:
    """提取页面里的斜线段，返回 (Rect, 方向)。

    Word 单元格支持对角线边框（w:tl2br / w:tr2bl），
    所以教材里「解决方案 / 考虑因素」这类斜线表头可以真正还原。
    """
    out = []
    try:
        drawings = page.get_drawings()
    except Exception:
        return out
    for d in drawings:
        if d.get("fill") is not None:
            continue
        for it in d.get("items", []):
            try:
                if it[0] != "l":
                    continue
                p, q = it[1], it[2]
                dx, dy = q.x - p.x, q.y - p.y
                ax, ay = abs(dx), abs(dy)
                if not (12 <= ax <= 300 and 8 <= ay <= 150):
                    continue
                if ax / max(ay, 1) < 0.4:
                    continue
                r = fitz.Rect(min(p.x, q.x), min(p.y, q.y),
                              max(p.x, q.x), max(p.y, q.y))
                kind = "tl2br" if (dx > 0) == (dy > 0) else "tr2bl"
                out.append((r, kind))
            except Exception:
                continue
    return out


def _slash_header(table, cells, keep, diags) -> tuple | None:
    """左上角单元格若有对角线，返回 (上三角文字, 下三角文字, 方向)。"""
    if not diags or not cells or not keep:
        return None
    try:
        rc = table.rows[0].cells[keep[0]]
        cb = _rect(rc) if rc else None
    except Exception:
        cb = None
    if cb is None:
        return None
    for r, kind in diags:
        if (abs(r.x0 - cb.x0) > 8 or abs(r.y0 - cb.y0) > 8
                or abs(r.x1 - cb.x1) > 14 or abs(r.y1 - cb.y1) > 14):
            continue
        try:
            raw = (table.extract() or [[]])[0][keep[0]] or ""
        except Exception:
            raw = ""
        parts = [p.strip() for p in str(raw).split("\n") if p.strip()]
        if len(parts) >= 2:
            return parts[0], parts[-1], kind
        txt = cells[0][0] or ""
        if " " in txt:
            a, b = txt.split(" ", 1)
            return a.strip(), b.strip(), kind
        return txt, "", kind
    return None


def _covers(intervals: list, lo: float, hi: float, tol: float = 2.5) -> bool:
    """若干线段首尾相接后能否连续覆盖 [lo, hi]。"""
    segs = sorted((max(lo, a), min(hi, b)) for a, b in intervals if b > lo and a < hi)
    cur = lo
    for a, b in segs:
        if b <= cur + tol:
            continue
        if a > cur + tol:
            return False
        cur = b
        if cur >= hi - tol:
            return True
    return cur >= hi - tol


def _grid_full_lines(hs: list, vs: list, tb: fitz.Rect) -> bool:
    """是否存在贯通整表宽/高的网格线。

    关键：很多 PDF 表格是「每个单元格一个矩形」画的，任何单条线段都只覆盖
    一格宽/高。必须把同一 y（或 x）上的分段首尾拼接后再判断，否则会把
    逐格画法的真表格误判成「没有贯通网格」的装饰文字框。
    """
    by_y: dict = {}
    for y, a, b in hs:
        if tb.y0 - 2 <= y <= tb.y1 + 2:
            by_y.setdefault(round(y, 1), []).append((a, b))
    h_ok = any(_covers(v, tb.x0, tb.x1) for v in by_y.values())
    by_x: dict = {}
    for x, a, b in vs:
        if tb.x0 - 2 <= x <= tb.x1 + 2:
            by_x.setdefault(round(x, 1), []).append((a, b))
    v_ok = any(_covers(v, tb.y0, tb.y1) for v in by_x.values())
    return bool(h_ok and v_ok)


def _grid_lacks_full_lines(hs: list, vs: list, tb: fitz.Rect) -> bool:
    return not _grid_full_lines(hs, vs, tb)


def _detached_rects(rects: list, tb: fitz.Rect, min_gap: float = 0.8) -> list:
    """表格区域内彼此分离、不共边的小矩形 = 独立文字框（网格格子是共边的）。"""
    inb = [r for r in rects
           if _overlap(r, tb) > 0.5 and r.height <= tb.height * 1.25]
    uniq: list = []
    for r in sorted(inb, key=lambda q: (q.y0, q.x0)):
        if not any(abs(r.x0 - u.x0) < 0.6 and abs(r.y0 - u.y0) < 0.6
                   and abs(r.x1 - u.x1) < 0.6 and abs(r.y1 - u.y1) < 0.6 for u in uniq):
            uniq.append(r)
    if len(uniq) < 2:
        return []
    for i, a in enumerate(uniq):
        for b in uniq[i + 1:]:
            if (abs(a.x1 - b.x0) < min_gap and abs(a.y0 - b.y0) < 1.5
                    and abs(a.y1 - b.y1) < 1.5):
                return []
            if (abs(a.y1 - b.y0) < min_gap and abs(a.x0 - b.x0) < 1.5
                    and abs(a.x1 - b.x1) < 1.5):
                return []
    return uniq


def _boxes_in_table(rects: list, tb: fitz.Rect) -> list:
    """表格区域内的候选文字框（用于剔除假表格后还原成 Word 字符边框）。"""
    out = [r for r in rects
           if _overlap(r, tb) > 0.5 and 8 <= r.width <= tb.width * 1.1
           and 6 <= r.height <= 60]
    return _dedup_boxes(out)


def _sentence_embedded(tb: fitz.Rect, blocks: list[dict],
                       inner_lines: list, page_w: float) -> bool:
    """表格是否只是「一句话中间的一段」。

    给关键词加的文字框永远嵌在句子里：同一行的左边有前缀、右边有后缀，
    且紧邻表格边界。独立真表格的同一行左右是页边距空白。
    注意 find_tables 常把框内文字拆成独立 line，所以不能只看与 bbox 相交的行，
    必须把表格 y 带内、但 x 落在 bbox 之外的行也纳入比较。
    """
    if not inner_lines or tb.width > page_w * 0.75:
        return False
    bands = [((r.y0 + r.y1) / 2, r.y0, r.y1) for r in inner_lines]
    for b in blocks:
        if b.get("type") != 0:
            continue
        for ln in b.get("lines", []):
            txt = "".join(s.get("text", "") for s in ln.get("spans", [])).strip()
            if len(txt) < 2:
                continue
            r = _rect(ln["bbox"])
            if not (r & tb).is_empty:
                continue
            cy = (r.y0 + r.y1) / 2
            if not any(y0 - 5 <= cy <= y1 + 5 for _, y0, y1 in bands):
                continue
            gap = (tb.x0 - r.x1) if r.x1 <= tb.x0 else (r.x0 - tb.x1)
            if 0 <= gap <= 30:
                return True
    return False


def _is_false_table(table, tb: fitz.Rect, blocks: list[dict],
                    hs: list, vs: list, rects: list,
                    page_w: float = 595.0) -> tuple[bool, list]:
    """返回 (是否装饰性文字框误判成的假表格, 其中的文字框列表)。

    三类假表格：
      A 分离小框被并成网格        -> detached + 正文跨列
      B 共边小框被并成单行网格     -> 嵌在句子中（左右同排有正文）
      C 散落多行的框被并成大网格   -> 网格不完整 + 正文跨列 / 嵌入句子

    真表格保护：网格完整、多行、单元格填充率高的，即使相邻有文字也不剔除。
    """
    inner: list[fitz.Rect] = []
    for b in blocks:
        if b.get("type") != 0:
            continue
        for ln in b.get("lines", []):
            if not any(s.get("text", "").strip() for s in ln.get("spans", [])):
                continue
            r = _rect(ln["bbox"])
            if not (r & tb).is_empty:
                inner.append(r)
    if not inner:
        return False, []

    detached = _detached_rects(rects, tb)
    full_grid = _grid_full_lines(hs, vs, tb)
    boxes = _boxes_in_table(rects, tb) or detached
    cross = any((tb.x0 - r.x0 > 6) or (r.x1 - tb.x1 > 6) for r in inner)
    xbounds = sorted({round(c[0], 1) for c in (table.cells or [])}
                     | {round(c[2], 1) for c in (table.cells or [])})
    span_cross = False
    if len(xbounds) >= 3:
        for r in inner:
            n = sum(1 for i in range(len(xbounds) - 1)
                    if r.x0 < xbounds[i + 1] - 1 and r.x1 > xbounds[i] + 1)
            if n >= 2:
                span_cross = True
                break

    # 真表格保护：完整网格 + 多行 + 大多数格子有文字
    try:
        rows = table.extract() or []
        total = len(rows) * max((len(r) for r in rows), default=0)
        filled = sum(1 for r in rows for c in r if c and str(c).strip())
        fill = filled / max(total, 1)
    except Exception:
        fill = 0.0
    strong_real = (full_grid and (table.row_count or 0) >= 3 and fill >= 0.7)

    embedded = _sentence_embedded(tb, blocks, inner, page_w)
    if strong_real:
        return False, []

    # B/C：句子中间的框（含共边单行框组），或跨列正文 + 不完整网格
    if embedded and boxes:
        return True, boxes
    if detached and (cross or span_cross or not full_grid):
        return True, detached
    if (cross or span_cross) and not full_grid:
        return True, boxes
    return False, []


def _dedup_boxes(boxes: list) -> list:
    out: list = []
    for r in sorted(boxes, key=lambda q: (q.y0, q.x0)):
        if not any(abs(r.x0 - u.x0) < 0.8 and abs(r.y0 - u.y0) < 0.8
                   and abs(r.x1 - u.x1) < 0.8 and abs(r.y1 - u.y1) < 0.8
                   for u in out):
            out.append(r)
    return out


def _collect_text_boxes(page: fitz.Page, rects: list, blocks: list[dict],
                        tables: list[dict]) -> list:
    """整页范围内找「框住文字的独立小矩形」，用于还原成 Word 字符边框。"""
    out = []
    pw = page.rect.width
    for r in rects:
        if not (8 <= r.width <= pw * 0.85 and 6 <= r.height <= 60):
            continue
        if any(_overlap(r, t["bbox"]) > 0.01 for t in tables):
            continue
        try:
            inner = page.get_textbox(r).strip()
        except Exception:
            inner = ""
        if not inner:          # 框里没有文字 = 装饰矩形，不是文字框
            continue
        out.append(r)
    return _dedup_boxes(out)


def _attach_chars(blocks: list[dict], page: fitz.Page) -> None:
    """给 dict 模式的 span 补上 rawdict 的逐字符 bbox（rawdict 的 span 没有 text 键）。"""
    try:
        raw = page.get_text("rawdict")["blocks"]
    except Exception:
        return
    rs = [s for b in raw if b.get("type") == 0
          for ln in b.get("lines", []) for s in ln.get("spans", [])]
    ds = [s for b in blocks if b.get("type") == 0
          for ln in b.get("lines", []) for s in ln.get("spans", [])]
    if len(rs) == len(ds):
        for s, r in zip(ds, rs):
            s["chars"] = r.get("chars", [])
    else:
        by_key = {(round(_rect(r["bbox"]).x0, 1), round(_rect(r["bbox"]).y0, 1),
                   round(_rect(r["bbox"]).y1, 1)): r.get("chars", []) for r in rs}
        for s in ds:
            b = _rect(s["bbox"])
            s["chars"] = by_key.get((round(b.x0, 1), round(b.y0, 1),
                                     round(b.y1, 1)), [])
    # rawdict 逐字符文本也可能是 PUA，须与 span.text 同步替换，
    # 否则按字符 bbox 切「哪些字在框里」时会输出旧的私有区字符。
    for s in ds:
        for c in s.get("chars", []):
            if c.get("c"):
                c["c"] = _normalize_text(c["c"])


def _iter_span_segments(span: dict, boxes: list):
    """按「属于哪个文字框」把一行文字切片，返回 (文本, 是否带框)。

    每个框单独成一个 run，才能还原成多个独立的小方框，而不是一整条长框。
    """
    text = span.get("text") or ""
    chars = span.get("chars")
    sb = _rect(span["bbox"])
    hit = [(i, r) for i, r in enumerate(boxes) if not (r & sb).is_empty]
    if not chars or not hit:
        if text:
            yield text, False
        return
    seq = "".join(c.get("c", "") for c in chars)
    if not seq:
        if text:
            yield text, False
        return

    def owner(c) -> int:
        cr = _rect(c["bbox"])
        cx, cy = (cr.x0 + cr.x1) / 2, (cr.y0 + cr.y1) / 2
        for idx, r in hit:
            if r.x0 - 0.5 <= cx <= r.x1 + 0.5 and r.y0 - 2 <= cy <= r.y1 + 2:
                return idx
        return -1

    owners = [owner(c) for c in chars]
    buf: list[str] = []
    cur = owners[0]
    for ch, o in zip(seq, owners):
        if o != cur:
            if buf:
                yield "".join(buf), cur >= 0
            buf = []
            cur = o
        buf.append(ch)
    if buf:
        yield "".join(buf), cur >= 0


def _set_run_border(run) -> None:
    """给 run 加字符边框，还原 PDF 里「给关键词加框」的视觉效果。"""
    from docx.oxml import OxmlElement
    rpr = run._element.get_or_add_rPr()
    bdr = rpr.find(qn("w:bdr"))
    if bdr is None:
        bdr = OxmlElement("w:bdr")
        rpr.append(bdr)
    bdr.set(qn("w:val"), "single")
    bdr.set(qn("w:sz"), "6")
    bdr.set(qn("w:space"), "1")
    bdr.set(qn("w:color"), "000000")


def _set_slash_cell(cell, paragraph, slash, base_size: float, font: str = "") -> None:
    """把左上角单元格还原成 Word 斜线表头。

    OOXML 的 w:tcBorders 支持 tl2br / tr2bl 对角线；沿对角线的两段文字
    分别右对齐 / 左对齐，对应 PDF 里「解决方案」「考虑因素」的位置。
    """
    from docx.oxml import OxmlElement
    upper, lower, kind = slash
    tcpr = cell._tc.get_or_add_tcPr()
    borders = tcpr.find(qn("w:tcBorders"))
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tcpr.append(borders)
    for child in list(borders):
        borders.remove(child)
    for edge in ("top", "left", "bottom", "right"):
        e = OxmlElement("w:" + edge)
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "4")
        e.set(qn("w:space"), "0")
        e.set(qn("w:color"), "000000")
        borders.append(e)
    diag = OxmlElement("w:" + ("tr2bl" if kind == "tr2bl" else "tl2br"))
    diag.set(qn("w:val"), "single")
    diag.set(qn("w:sz"), "4")
    diag.set(qn("w:space"), "0")
    diag.set(qn("w:color"), "000000")
    borders.append(diag)

    latin, eastasia = _clean_font(font)
    sz = Pt(max(8, min(base_size - 0.5, 11)))
    right_first = kind != "tr2bl"
    paragraph.alignment = (WD_ALIGN_PARAGRAPH.RIGHT if right_first
                           else WD_ALIGN_PARAGRAPH.LEFT)
    r1 = paragraph.add_run(upper)
    r1.font.size = sz
    _set_run_font(r1, latin, eastasia)
    if lower:
        p2 = cell.add_paragraph()
        p2.paragraph_format.space_before = Pt(0)
        p2.paragraph_format.space_after = Pt(0)
        p2.alignment = (WD_ALIGN_PARAGRAPH.LEFT if right_first
                        else WD_ALIGN_PARAGRAPH.RIGHT)
        r2 = p2.add_run(lower)
        r2.font.size = sz
        _set_run_font(r2, latin, eastasia)


def _collect_tables(page: fitz.Page, enabled: bool,
                    blocks: list[dict] | None = None,
                    geom: tuple | None = None,
                    text_boxes: list | None = None,
                    filter_false: bool = True,
                    stats: dict | None = None,
                    page_shades: list | None = None,
                    keep_images: bool = True,
                    wm_sigs: set | None = None) -> list[dict]:
    if not enabled:
        return []
    out = []
    try:
        with contextlib.redirect_stdout(io.StringIO()), warnings.catch_warnings():
            warnings.simplefilter("ignore")
            finder = page.find_tables()
            tables = finder.tables
    except Exception:
        return out
    src_blocks = blocks if blocks is not None else page.get_text("dict")["blocks"]
    hs, vs, rects = geom if geom is not None else _draw_segments(page)
    diags = _diagonal_segments(page)
    dropped = 0
    for t in tables:
        cells, keep = _table_cells(t, with_keep=True)
        if wm_sigs and cells:
            cells = _table_cells_from_chars(t, cells, keep, page, wm_sigs)
        if not cells or len(cells) < 1 or len(cells[0]) < 2:
            continue
        tb = _rect(t.bbox)
        if filter_false:
            bad, boxes = _is_false_table(t, tb, src_blocks, hs, vs, rects,
                                         page.rect.width)
            if bad:
                dropped += 1
                if text_boxes is not None:
                    text_boxes.extend(boxes)
                continue
        fonts: Counter = Counter()
        sizes: Counter = Counter()
        for b in src_blocks:
            if b.get("type") != 0 or _overlap(_rect(b["bbox"]), tb) < 0.3:
                continue
            for ln in b.get("lines", []):
                for s in ln.get("spans", []):
                    n = len(s.get("text", ""))
                    fonts[s.get("font", "")] += n
                    sizes[round(s.get("size", 10), 1)] += n
        meta = _table_geometry(t, cells, keep, src_blocks, page, tb, page_shades)
        # 落在表格里的图片：editable 旧版会整块跳过导致丢图，这里挂到对应单元格
        cell_images: dict = {}
        if keep_images:
            for b in src_blocks:
                if b.get("type") != 1 or not b.get("image"):
                    continue
                rb = _rect(b["bbox"])
                if _overlap(rb, tb) < 0.5:
                    continue
                cx, cy = (rb.x0 + rb.x1) / 2, (rb.y0 + rb.y1) / 2
                for ri, row in enumerate(t.rows):
                    if ri >= len(cells):
                        break
                    placed = False
                    for k, cb in enumerate(row.cells or []):
                        if k not in keep or not cb:
                            continue
                        cr = _rect(cb)
                        if cr.x0 - 1 <= cx <= cr.x1 + 1 and cr.y0 - 1 <= cy <= cr.y1 + 1:
                            ci = keep.index(k)
                            if ci < len(cells[0]):
                                cell_images.setdefault((ri, ci), []).append(
                                    (b["image"], rb.width, rb.height))
                            placed = True
                            break
                    if placed:
                        break
        out.append({"bbox": tb, "cells": cells,
                    "font": fonts.most_common(1)[0][0] if fonts else "",
                    "size": float(sizes.most_common(1)[0][0]) if sizes else 10.0,
                    "slash": _slash_header(t, cells, keep, diags),
                    "cell_images": cell_images,
                    **meta})
    if text_boxes is not None:
        text_boxes.extend(_collect_text_boxes(page, rects, src_blocks, out))
        text_boxes[:] = _dedup_boxes(text_boxes)
    if stats is not None:
        stats["false_tables"] = stats.get("false_tables", 0) + dropped
        stats["text_boxes"] = stats.get("text_boxes", 0) + len(text_boxes or [])
    return out


_END_PUNCT = set("。！？!?；;…")
_START_RE = re.compile(
    r"^\s*(\d+(\.\d+)+|[•·▪◦*\-]|第[一二三四五六七八九十百零〇\d]+[章节篇]"
    r"|\([一二三四五六七八九十\d]+\))")


def _merge_paragraph_items(items: list[dict], page_w: float, base_size: float) -> list[dict]:
    """PDF 常把一个段落拆成多个 text block；按行距/对齐/语义启发式合并。"""
    right_edge = max((it["bbox"].x1 for it in items if it["kind"] == "text"),
                     default=page_w * 0.88)
    out: list[dict] = []
    for it in items:
        if not out or out[-1]["kind"] != "text" or it["kind"] != "text":
            out.append(it)
            continue
        p, c = out[-1], it
        pb, cb = p["bbox"], c["bbox"]
        ps, cs = p["style"], c["style"]
        plines = p["block"].get("lines", [])
        line_h = pb.height / max(1, len(plines))
        gap = cb.y0 - pb.y1
        ptxt, ctxt = p["text"].rstrip(), c["text"].lstrip()
        cond = (
            abs(ps["size"] - cs["size"]) <= 0.4
            and (ps["flags"] & 16) == (cs["flags"] & 16)
            and _heading_level(ps["size"], base_size, ptxt) is None
            and _heading_level(cs["size"], base_size, ctxt) is None
            and abs(cb.x0 - pb.x0) <= max(3.0, ps["size"] * 0.35)
            and -3.0 <= gap <= max(8.0, line_h * 0.75)
            and p.get("col", 0) == c.get("col", 0)
            and (pb.x1 >= right_edge - max(2 * ps["size"], 20)
                 or (ptxt and ptxt[-1] not in _END_PUNCT
                     and not _START_RE.match(ctxt)))
        )
        if cond:
            sep = _join_sep(ptxt, ctxt)
            p["text"] = (ptxt[:-1] + ctxt) if sep is None else (ptxt + sep + ctxt)
            p["block"] = {**p["block"], "lines": plines + c["block"].get("lines", [])}
            p["bbox"] = pb | cb
            continue
        out.append(it)
    return out


# ----------------------------------------------------------------------------
# Word 文档骨架
# ----------------------------------------------------------------------------
def _remove_doc_grid(sec) -> None:
    """移除文档网格，否则中文 Word 会把精确行距吸附到网格上。"""
    sect_pr = sec._sectPr
    grid = sect_pr.find(qn("w:docGrid"))
    if grid is not None:
        sect_pr.remove(grid)


def _setup_word(doc: Document, pdf: fitz.Document, base_size: float,
                editable: bool = True, layout: bool = False) -> tuple[float, float]:
    rect = pdf[0].rect
    sec = doc.sections[0]
    sec.page_width = Pt(rect.width)
    # layout 模式留 3% 页高余量，避免精确行距累积误差导致内容溢出串页
    sec.page_height = Pt(rect.height * (1.03 if layout else 1.0))
    if layout:
        sec.left_margin = sec.right_margin = Pt(0)
        sec.top_margin = sec.bottom_margin = Pt(0)
    elif editable:
        minx, maxx = rect.width * 0.12, rect.width * 0.88
        for b in pdf[0].get_text("dict")["blocks"]:
            if b.get("type") == 0:
                r = _rect(b["bbox"])
                if r.y0 > rect.height * 0.1 and r.y1 < rect.height * 0.9:
                    minx, maxx = min(minx, r.x0), max(maxx, r.x1)
        sec.left_margin = Pt(_clamp(minx, 28, 90))
        sec.right_margin = Pt(_clamp(rect.width - maxx, 28, 90))
        sec.top_margin = Pt(45)
        sec.bottom_margin = Pt(45)
    else:
        sec.left_margin = sec.right_margin = Pt(rect.width * 0.01)
        sec.top_margin = sec.bottom_margin = Pt(0)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(base_size)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    _set_style_eastasia(normal, "宋体")
    normal.paragraph_format.space_after = Pt(4)
    normal.paragraph_format.line_spacing = 1.25

    for name, scale in (("Heading 1", 1.85), ("Heading 2", 1.48), ("Heading 3", 1.22)):
        try:
            st = doc.styles[name]
        except KeyError:
            continue
        st.font.name = "Arial"
        st.font.size = Pt(base_size * scale)
        st.font.bold = True
        st.font.color.rgb = RGBColor(0, 0, 0)
        _set_style_eastasia(st, "微软雅黑")
        st.paragraph_format.space_before = Pt(10)
        st.paragraph_format.space_after = Pt(6)
        st.paragraph_format.keep_with_next = True
    _remove_doc_grid(sec)
    # Length 相减结果为 EMU，1 pt = 12700 EMU；后续图片缩放统一用 pt
    return (sec.page_width - sec.left_margin - sec.right_margin) / 12700.0, \
           (sec.page_height - sec.top_margin - sec.bottom_margin) / 12700.0


def _set_style_eastasia(style, name: str) -> None:
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        from docx.oxml import OxmlElement
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), name)


def _picture_width(stream: io.BytesIO, wanted_pt: float, usable_pt: float,
                   max_h_pt: float = 0) -> float:
    wanted_pt = min(wanted_pt, usable_pt)
    if max_h_pt > 0:
        try:
            from PIL import Image
            stream.seek(0)
            im = Image.open(stream)
            ratio = im.height / max(im.width, 1)
            if wanted_pt * ratio > max_h_pt:
                wanted_pt = max_h_pt / ratio
        except Exception:
            pass
    stream.seek(0)
    return max(wanted_pt, 10.0)


def _set_table_indent(tab, pt: float) -> None:
    """用 w:tblInd 还原表格在页面中的水平位置（pt → twips）。"""
    from docx.oxml import OxmlElement
    pr = tab._tbl.tblPr
    ind = pr.find(qn("w:tblInd"))
    if ind is None:
        ind = OxmlElement("w:tblInd")
        try:
            pr.insert_element_before(ind, "w:tblBorders", "w:shd", "w:tblLayout",
                                     "w:tblCellMar", "w:tblLook", "w:tblCaption",
                                     "w:tblDescription", "w:tblPrChange")
        except Exception:
            pr.append(ind)
    ind.set(qn("w:w"), str(int(max(0.0, pt) * 20)))
    ind.set(qn("w:type"), "dxa")


def _alignment_for(bbox: fitz.Rect, left: float, right: float):
    """按 bbox 相对内容区的位置推断对齐方式。"""
    lgap, rgap = bbox.x0 - left, right - bbox.x1
    if lgap > 18 and abs(lgap - rgap) < 14:
        return WD_ALIGN_PARAGRAPH.CENTER
    if lgap > 30 and rgap < 18 and lgap > rgap * 3:
        return WD_ALIGN_PARAGRAPH.RIGHT
    return WD_ALIGN_PARAGRAPH.LEFT


def _apply_geometry(p, *, space_before: float = 0.0, space_after: float = 0.0,
                    line_h: float = 0.0, left_indent: float = 0.0,
                    right_indent: float = 0.0, align=None) -> None:
    """把 PDF 的几何信息写到段落属性上；行距为精确值（EXACTLY）。"""
    pf = p.paragraph_format
    pf.space_before = Pt(max(0.0, space_before))
    pf.space_after = Pt(max(0.0, space_after))
    pf.left_indent = Pt(max(0.0, left_indent))
    pf.right_indent = Pt(max(0.0, right_indent))
    if line_h > 0:
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(line_h)
    if align is not None:
        p.alignment = align


# ----------------------------------------------------------------------------
# 转换：可编辑模式
# ----------------------------------------------------------------------------
def _convert_editable(pdf: fitz.Document, out: str, opt: Options, res: Result) -> None:
    base_size = _base_font_size(pdf)
    word = Document()
    usable_w, usable_h = _setup_word(word, pdf, base_size, editable=True)
    total = len(pdf)

    for pno, page in enumerate(pdf):
        opt.check_cancel()
        opt.tick(pno + 1, total, f"解析第 {pno + 1}/{total} 页")
        blocks = page.get_text("dict")["blocks"]
        _normalize_blocks(blocks)
        _drop_watermarks(blocks, opt.watermark_sigs)
        ph = page.rect.height
        geom = _draw_segments(page)
        page_shades = _shading_rects(page) if opt.keep_shading else []
        boxes: list | None = [] if opt.keep_text_boxes else None
        stats: dict = {}
        tables = _collect_tables(page, opt.detect_tables, blocks, geom, boxes,
                                 opt.filter_false_tables, stats,
                                 page_shades, opt.keep_images,
                                 opt.watermark_sigs)
        boxes = boxes or []
        para_shades = [(r, c) for r, c in page_shades
                       if not any(_overlap(r, t["bbox"]) > 0.35 for t in tables)]
        if boxes:
            _attach_chars(blocks, page)
        if stats.get("false_tables"):
            opt.emit(f"  第 {pno + 1} 页：剔除 {stats['false_tables']} 处「文字框误判表格」，"
                     f"还原 {len(boxes)} 个文字框（文字仍可编辑、保留边框）")
        split = _detect_split(blocks, page.rect.width, opt.columns)

        claimed = {id(img[0]) for t in tables
                   for lst in t.get("cell_images", {}).values() for img in lst}
        items: list[dict] = []
        for b in blocks:
            bbox = _rect(b["bbox"])
            kind = b.get("type", 0)
            in_table = any(_overlap(bbox, t["bbox"]) > 0.5 for t in tables)
            if kind == 0:
                if opt.drop_header_footer and (
                        bbox.y1 < ph * opt.header_ratio
                        or bbox.y0 > ph * opt.footer_ratio):
                    if _is_header_footer(_block_text(b), opt.header_texts):
                        continue
                if in_table:
                    continue
                txt = _block_text(b)
                if not txt:
                    continue
                items.append({"kind": "text", "bbox": bbox, "block": b, "text": txt,
                              "style": _block_style(b)})
            elif kind == 1 and opt.keep_images:
                if id(b.get("image")) in claimed:
                    continue
                data = b.get("image")
                if not data or bbox.width < opt.image_min_pt or bbox.height < opt.image_min_pt:
                    continue
                items.append({"kind": "image", "bbox": bbox, "data": data})
        for t in tables:
            items.append({"kind": "table", **t})

        for it in items:
            r = it["bbox"]
            it["col"] = 1 if (split is not None and (r.x0 + r.x1) / 2 >= split) else 0
        items.sort(key=lambda it: (it["col"], round(it["bbox"].y0, 1), it["bbox"].x0))
        items = _merge_paragraph_items(items, page.rect.width, base_size)
        # 用 page_break_before 保持页边界，避免 add_page_break 产生多余空段
        pb_pending = opt.keep_page_breaks and pno > 0
        sec = word.sections[0]
        left_pt = sec.left_margin.pt
        right_pt = sec.page_width.pt - sec.right_margin.pt
        top_pt = sec.top_margin.pt
        prev_bottom = 0.0   # 上一元素底部（相对 Word 正文区顶部）

        for it in items:
            bbox = it["bbox"]
            if it["kind"] == "text":
                st = it["style"]
                txt = it["text"]
                lvl = _heading_level(st["size"], base_size, txt)
                p = word.add_paragraph(style=f"Heading {lvl}" if lvl else "Normal")
                if pb_pending:
                    p.paragraph_format.page_break_before = True
                    pb_pending = False
                if opt.exact_style:
                    n_lines = max(1, len(it["block"].get("lines", [])))
                    line_h = max(bbox.height / n_lines, st["size"] * 1.15)
                    gap = max(0.0, bbox.y0 - top_pt - prev_bottom)
                    align = _alignment_for(bbox, left_pt, right_pt)
                    li = (0.0 if align != WD_ALIGN_PARAGRAPH.LEFT
                          else max(0.0, bbox.x0 - left_pt))
                    _apply_geometry(p, space_before=min(gap, 60), line_h=line_h,
                                    left_indent=li, align=align)
                    p.paragraph_format.keep_with_next = False
                elif lvl is None and bbox.x0 > page.rect.width * 0.18:
                    p.paragraph_format.left_indent = Pt(min(bbox.x0 - 40, 60))
                latin, eastasia = _clean_font(st["font"])
                main_flags, main_size, main_color = st["flags"], st["size"], st["color"]
                prev_line = ""
                for ln_i, ln in enumerate(it["block"].get("lines", [])):
                    spans = sorted(ln.get("spans", []), key=lambda s: s["bbox"][0])
                    cur_line = "".join(s.get("text", "") for s in spans)
                    if ln_i > 0 and p.runs:
                        sep = _join_sep(prev_line, cur_line)
                        if sep is None:
                            last = p.runs[-1]
                            last.text = last.text[:-1]
                        elif sep:
                            p.add_run(sep)
                    prev_line = cur_line
                    for s in spans:
                        t = s.get("text", "")
                        if not t:
                            continue
                        for seg, in_box in _iter_span_segments(s, boxes):
                            if not seg:
                                continue
                            run = p.add_run(seg)
                            flags = s.get("flags", 0)
                            if bool(flags & 16) != bool(main_flags & 16) and (flags & 16):
                                run.bold = True
                            if bool(flags & 2) != bool(main_flags & 2) and (flags & 2):
                                run.italic = True
                            c = s.get("color", 0)
                            if c and c != main_color and c != 0:
                                run.font.color.rgb = _color(c)
                            if opt.exact_style or abs(s.get("size", base_size) - main_size) > 0.4:
                                run.font.size = Pt(s.get("size", main_size))
                            sl, se = _clean_font(s.get("font", ""))
                            if sl != latin or se != eastasia:
                                _set_run_font(run, sl, se)
                            if in_box:
                                _set_run_border(run)
                            if para_shades:
                                sh = _shade_for(_rect(s["bbox"]), para_shades)
                                if sh:
                                    _set_run_shading(run, sh)
                if main_flags & 16:
                    for run in p.runs:
                        run.bold = True
                if main_flags & 2:
                    for run in p.runs:
                        run.italic = True
                if main_color and main_color != 0:
                    for run in p.runs:
                        run.font.color.rgb = _color(main_color)
                _set_run_font(p.runs[0] if p.runs else p.add_run(""), None, eastasia)
                if opt.exact_style:
                    prev_bottom = bbox.y1 - top_pt
                res.paragraphs += 1
                res.chars += len(txt)

            elif it["kind"] == "table":
                cells = it["cells"]
                if not cells:
                    continue
                if pb_pending:
                    anchor = word.add_paragraph()
                    anchor.paragraph_format.page_break_before = True
                    anchor.paragraph_format.space_after = Pt(0)
                    anchor.add_run("").font.size = Pt(1)
                    pb_pending = False
                tab = word.add_table(rows=len(cells), cols=len(cells[0]))
                tab.style = "Table Grid"
                tab.alignment = it.get("table_align", WD_TABLE_ALIGNMENT.CENTER)
                tab.autofit = False
                if tab.alignment == WD_TABLE_ALIGNMENT.LEFT:
                    _set_table_indent(tab, max(0.0, bbox.x0 - left_pt))
                ncol = len(cells[0])
                colw = it.get("col_widths") or [bbox.width / ncol] * ncol
                aligns = (it.get("aligns")
                          or [[WD_ALIGN_PARAGRAPH.LEFT] * ncol for _ in cells])
                slash = it.get("slash")
                shades = it.get("shades") or [[None] * ncol for _ in cells]
                cimgs = it.get("cell_images", {})
                for c_i, w in enumerate(colw):
                    tab.columns[c_i].width = Pt(w)
                for r_i, row in enumerate(cells):
                    for c_i, val in enumerate(row):
                        cell = tab.cell(r_i, c_i)
                        cell.width = Pt(colw[c_i])
                        if opt.keep_shading and r_i < len(shades) and c_i < len(shades[r_i]):
                            if shades[r_i][c_i]:
                                _set_cell_shading(cell, shades[r_i][c_i])
                        cp = cell.paragraphs[0]
                        cp.paragraph_format.space_after = Pt(0)
                        cp.alignment = aligns[r_i][c_i]
                        if r_i == 0 and c_i == 0 and slash:
                            _set_slash_cell(cell, cp, slash,
                                            it.get("size", base_size),
                                            it.get("font", ""))
                        else:
                            run = cp.add_run(val)
                            run.font.size = Pt(max(8, min(it.get("size", base_size) - 0.5, 12)))
                            if r_i == 0:
                                run.bold = True
                            latin, eastasia = _clean_font(it.get("font", ""))
                            _set_run_font(run, latin, eastasia)
                        for data, iw, ih in (cimgs.get((r_i, c_i)) or []):
                            stream = _safe_image(data)
                            if stream is None:
                                continue
                            try:
                                cp.add_run().add_picture(
                                    stream, width=Pt(max(10.0, min(iw, colw[c_i] - 8))))
                                res.images += 1
                            except Exception:
                                pass
                if opt.exact_style:
                    prev_bottom = bbox.y1 - top_pt
                res.tables += 1

            else:  # image
                stream = _safe_image(it["data"])
                w = _picture_width(stream, bbox.width, usable_w, usable_h * 0.85)
                p = word.add_paragraph()
                if pb_pending:
                    p.paragraph_format.page_break_before = True
                    pb_pending = False
                if opt.exact_style:
                    gap = max(0.0, bbox.y0 - top_pt - prev_bottom)
                    _apply_geometry(p, space_before=min(gap, 60),
                                    left_indent=max(0.0, bbox.x0 - left_pt),
                                    align=WD_ALIGN_PARAGRAPH.LEFT)
                else:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p.paragraph_format.space_before = Pt(2)
                    p.paragraph_format.space_after = Pt(6)
                try:
                    if opt.exact_style:
                        p.add_run().add_picture(stream, width=Pt(w), height=Pt(bbox.height))
                    else:
                        p.add_run().add_picture(stream, width=Pt(w))
                    if opt.exact_style:
                        prev_bottom = bbox.y1 - top_pt
                    res.images += 1
                except Exception as e:
                    opt.emit(f"  跳过一张图片：{e}")

        res.pages += 1

    word.core_properties.title = os.path.splitext(os.path.basename(out))[0]
    word.core_properties.comments = "由 pdf2word 本地离线转换生成（PyMuPDF + python-docx）"
    word.save(out)


# ----------------------------------------------------------------------------
# 转换：精确版面模式（可编辑 + 样式贴近原件）
# ----------------------------------------------------------------------------
def _convert_layout(pdf: fitz.Document, out: str, opt: Options, res: Result) -> None:
    """逐行重建：页面零边距 + 精确行距/段前距/左缩进/制表位，坐标对齐 PDF。
    代价：每行是独立段落，二次编辑体验不如 editable 模式。
    """
    base_size = _base_font_size(pdf)
    word = Document()
    usable_w, usable_h = _setup_word(word, pdf, base_size, editable=True, layout=True)
    sec = word.sections[0]
    left_pt = sec.left_margin.pt
    total = len(pdf)

    for pno, page in enumerate(pdf):
        opt.check_cancel()
        opt.tick(pno + 1, total, f"精确定位第 {pno + 1}/{total} 页")
        ph = page.rect.height
        blocks = page.get_text("dict")["blocks"]
        _normalize_blocks(blocks)
        _drop_watermarks(blocks, opt.watermark_sigs)
        geom = _draw_segments(page)
        page_shades = _shading_rects(page) if opt.keep_shading else []
        boxes: list | None = [] if opt.keep_text_boxes else None
        stats: dict = {}
        tables = _collect_tables(page, opt.detect_tables, blocks, geom, boxes,
                                 opt.filter_false_tables, stats,
                                 page_shades, opt.keep_images,
                                 opt.watermark_sigs)
        boxes = boxes or []
        para_shades = [(r, c) for r, c in page_shades
                       if not any(_overlap(r, t["bbox"]) > 0.35 for t in tables)]
        claimed = {id(img[0]) for t in tables
                   for lst in t.get("cell_images", {}).values() for img in lst}
        if boxes:
            _attach_chars(blocks, page)
        if stats.get("false_tables"):
            opt.emit(f"  第 {pno + 1} 页：剔除 {stats['false_tables']} 处「文字框误判表格」，"
                     f"还原 {len(boxes)} 个文字框（文字仍可编辑、保留边框）")
        hf_drop = opt.drop_header_footer and not opt.layout_keep_hf
        units: list[dict] = []

        for b in blocks:
            bbox = _rect(b["bbox"])
            kind = b.get("type", 0)
            if kind == 0:
                if hf_drop and (bbox.y1 < ph * opt.header_ratio
                                or bbox.y0 > ph * opt.footer_ratio):
                    if _is_header_footer(_block_text(b), opt.header_texts):
                        continue
                if any(_overlap(bbox, t["bbox"]) > 0.5 for t in tables):
                    continue
                for ln in b.get("lines", []):
                    spans = [s for s in sorted(ln.get("spans", []),
                                               key=lambda s: s["bbox"][0])
                             if s.get("text", "").strip()]
                    if not spans:
                        continue
                    lb = _rect(ln["bbox"])
                    size = max(s.get("size", base_size) for s in spans)
                    units.append({"kind": "text", "bbox": lb, "spans": spans,
                                  "size": size,
                                  "line_h": max(lb.height, size * 1.15)})
            elif kind == 1 and opt.keep_images:
                data = b.get("image")
                if id(data) in claimed:
                    continue
                if not data or bbox.width < opt.image_min_pt or bbox.height < opt.image_min_pt:
                    continue
                units.append({"kind": "image", "bbox": bbox, "data": data,
                              "line_h": bbox.height + 2.0})
        for t in tables:
            units.append({"kind": "table", **t,
                          "line_h": t.get("total_height", t["bbox"].height)})

        units.sort(key=lambda u: (u["bbox"].y0, u["bbox"].x0))
        groups: list[list[dict]] = []
        for u in units:
            if (u["kind"] == "text" and groups and groups[-1][0]["kind"] == "text"
                    and abs(groups[-1][0]["bbox"].y0 - u["bbox"].y0) <= 2.5):
                groups[-1].append(u)
            else:
                groups.append([u])

        first_y = groups[0][0]["bbox"].y0 if groups else 1.0
        # 页顶占位段落：用精确行高把第一个元素推到 PDF 的原始 y 坐标
        spacer = word.add_paragraph()
        if pno > 0 and opt.keep_page_breaks:
            spacer.paragraph_format.page_break_before = True
        _apply_geometry(spacer, line_h=max(first_y, 1.0))
        spacer.add_run("").font.size = Pt(1)
        placed_bottom = first_y

        for group in groups:
            head = group[0]
            if head["kind"] != "text":
                group = [head]
            y0 = min(u["bbox"].y0 for u in group)
            line_h = max(u["line_h"] for u in group)
            gap = max(0.0, y0 - placed_bottom)

            if head["kind"] == "text":
                p = word.add_paragraph()
                x0 = min(u["bbox"].x0 for u in group)
                xmax = max(u["bbox"].x0 for u in group)
                use_tabs = len(group) > 1 and xmax - x0 > 20
                _apply_geometry(p, space_before=min(gap, ph), line_h=line_h,
                                left_indent=max(0.0, x0 - left_pt),
                                align=WD_ALIGN_PARAGRAPH.LEFT)
                for i, u in enumerate(group):
                    if i > 0 and use_tabs:
                        p.add_run("\t")
                        p.paragraph_format.tab_stops.add_tab_stop(
                            Pt(max(0.0, u["bbox"].x0 - left_pt)))
                    elif i > 0:
                        p.add_run(" ")
                    for s in u["spans"]:
                        for seg, in_box in _iter_span_segments(s, boxes):
                            if not seg:
                                continue
                            run = p.add_run(seg)
                            size = s.get("size", base_size)
                            run.font.size = Pt(size)
                            flags = s.get("flags", 0)
                            if flags & 16:
                                run.bold = True
                            if flags & 2:
                                run.italic = True
                            c = s.get("color", 0)
                            if c:
                                run.font.color.rgb = _color(c)
                            latin, eastasia = _clean_font(s.get("font", ""))
                            _set_run_font(run, latin, eastasia)
                            if in_box:
                                _set_run_border(run)
                            if para_shades:
                                sh = _shade_for(_rect(s["bbox"]), para_shades)
                                if sh:
                                    _set_run_shading(run, sh)
                        res.chars += len(s.get("text", ""))
                res.paragraphs += 1

            elif head["kind"] == "table":
                cells = head["cells"]
                if not cells:
                    continue
                anchor = word.add_paragraph()
                _apply_geometry(anchor, space_before=min(gap, ph), line_h=1.0)
                anchor.add_run("").font.size = Pt(1)
                tab = word.add_table(rows=len(cells), cols=len(cells[0]))
                tab.style = "Table Grid"
                tab.alignment = head.get("table_align", WD_TABLE_ALIGNMENT.LEFT)
                tab.autofit = False
                if tab.alignment == WD_TABLE_ALIGNMENT.LEFT:
                    _set_table_indent(tab, head["bbox"].x0 - left_pt)
                ncol = len(cells[0])
                colw = head.get("col_widths") or [head["bbox"].width / ncol] * ncol
                rowh = (head.get("row_heights")
                        or [head["bbox"].height / len(cells)] * len(cells))
                aligns = (head.get("aligns")
                          or [[WD_ALIGN_PARAGRAPH.LEFT] * ncol for _ in cells])
                slash = head.get("slash")
                shades = head.get("shades") or [[None] * ncol for _ in cells]
                cimgs = head.get("cell_images", {})
                for c_i, w in enumerate(colw):
                    tab.columns[c_i].width = Pt(w)
                for r_i, row in enumerate(cells):
                    tab.rows[r_i].height = Pt(rowh[r_i])
                    tab.rows[r_i].height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
                    for c_i, val in enumerate(row):
                        cell = tab.cell(r_i, c_i)
                        cell.width = Pt(colw[c_i])
                        if opt.keep_shading and r_i < len(shades) and c_i < len(shades[r_i]):
                            if shades[r_i][c_i]:
                                _set_cell_shading(cell, shades[r_i][c_i])
                        cp = cell.paragraphs[0]
                        cp.paragraph_format.space_after = Pt(0)
                        cp.paragraph_format.space_before = Pt(0)
                        cp.paragraph_format.line_spacing = 1.0
                        cp.alignment = aligns[r_i][c_i]
                        if r_i == 0 and c_i == 0 and slash:
                            _set_slash_cell(cell, cp, slash,
                                            head.get("size", base_size),
                                            head.get("font", ""))
                        else:
                            run = cp.add_run(val)
                            run.font.size = Pt(max(8, min(head.get("size", base_size) - 0.5, 12)))
                            if r_i == 0:
                                run.bold = True
                            _set_run_font(run, *_clean_font(head.get("font", "")))
                        for data, iw, ih in (cimgs.get((r_i, c_i)) or []):
                            stream = _safe_image(data)
                            if stream is None:
                                continue
                            try:
                                cp.add_run().add_picture(
                                    stream, width=Pt(max(10.0, min(iw, colw[c_i] - 8))))
                                res.images += 1
                            except Exception:
                                pass
                res.tables += 1

            else:  # image
                stream = _safe_image(head["data"])
                w = _picture_width(stream, head["bbox"].width, usable_w)
                p = word.add_paragraph()
                _apply_geometry(p, space_before=min(gap, ph), line_h=head["line_h"],
                                left_indent=max(0.0, head["bbox"].x0 - left_pt),
                                align=WD_ALIGN_PARAGRAPH.LEFT)
                try:
                    p.add_run().add_picture(stream, width=Pt(w),
                                            height=Pt(head["bbox"].height))
                    res.images += 1
                except Exception as e:
                    opt.emit(f"  跳过一张图片：{e}")
            placed_bottom = y0 + line_h
        res.pages += 1

    word.core_properties.title = os.path.splitext(os.path.basename(out))[0]
    word.core_properties.comments = "由 pdf2word 本地离线转换生成（精确版面模式）"
    word.save(out)


# ----------------------------------------------------------------------------
# 转换：原样保真模式
# ----------------------------------------------------------------------------
def _convert_image(pdf: fitz.Document, out: str, opt: Options, res: Result) -> None:
    word = Document()
    usable_w, usable_h = _setup_word(word, pdf, 10.5, editable=False)
    total = len(pdf)
    for pno, page in enumerate(pdf):
        opt.check_cancel()
        opt.tick(pno + 1, total, f"渲染第 {pno + 1}/{total} 页")
        pix = page.get_pixmap(dpi=opt.dpi, alpha=False)
        stream = io.BytesIO(pix.tobytes("png"))
        w = _picture_width(stream, float(page.rect.width), usable_w, usable_h)
        p = word.add_paragraph()
        pf = p.paragraph_format
        pf.space_before = pf.space_after = Pt(0)
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(min(usable_h, w * pix.height / pix.width))
        if pno > 0 and opt.keep_page_breaks:
            pf.page_break_before = True
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(stream, width=Pt(w))
        res.images += 1
        res.pages += 1
    word.core_properties.title = os.path.splitext(os.path.basename(out))[0]
    word.core_properties.comments = f"由 pdf2word 本地离线转换生成（页面图像，{opt.dpi} DPI）"
    word.save(out)


# ----------------------------------------------------------------------------
# 模式判定 / 对外接口
# ----------------------------------------------------------------------------
def _body_chars(page: fitz.Page, wm_sigs: set | None = None) -> int:
    """正文字符数（剔除水印行），供 auto 模式判定文字层。"""
    if not wm_sigs:
        return len(page.get_text().strip())
    n = 0
    for b in page.get_text("dict")["blocks"]:
        if b.get("type") != 0:
            continue
        for ln in b.get("lines", []):
            dr = tuple(round(float(v), 2) for v in ln.get("dir", (1, 0)))
            if any((dr[0], dr[1], s.get("font", ""),
                    round(float(s.get("size", 0)), 1)) in wm_sigs
                   for s in ln.get("spans", [])):
                continue
            n += len("".join(s.get("text", "") for s in ln.get("spans", [])))
    return n


def detect_mode(pdf: fitz.Document, wm_sigs: set | None = None) -> str:
    n = min(3, len(pdf))
    if n == 0:
        return "image"
    chars = sum(_body_chars(pdf[i], wm_sigs) for i in range(n))
    return "layout" if chars / n >= 30 else "image"


def convert_pdf(src: str, dst: str | None = None, opt: Options | None = None) -> Result:
    opt = opt or Options()
    res = Result(source=os.path.abspath(src))
    t0 = time.time()
    pdf = None
    try:
        if not os.path.isfile(src):
            raise FileNotFoundError(f"找不到文件：{src}")
        if not src.lower().endswith(".pdf"):
            raise ValueError("仅支持 .pdf 输入")
        dst = dst or os.path.splitext(src)[0] + ".docx"
        if os.path.isdir(dst):
            dst = os.path.join(dst, os.path.splitext(os.path.basename(src))[0] + ".docx")
        if os.path.abspath(dst) == os.path.abspath(src):
            raise ValueError("输出路径不能与输入相同")
        os.makedirs(os.path.dirname(os.path.abspath(dst)) or ".", exist_ok=True)

        pdf = fitz.open(src)
        if pdf.needs_pass:
            if not opt.password or not pdf.authenticate(opt.password):
                raise PermissionError("PDF 已加密，需提供正确口令")
        if len(pdf) == 0:
            raise ValueError("PDF 没有页面")

        opt.watermark_sigs = (_watermark_signatures(pdf)
                              if opt.drop_watermark else set())
        opt.header_texts = (_header_footer_texts(pdf)
                            if opt.drop_header_footer else set())
        if opt.watermark_sigs:
            opt.emit(f"  检测到水印文字（旋转/跨页重复）{len(opt.watermark_sigs)} 组 → 自动过滤")
        mode = detect_mode(pdf, opt.watermark_sigs) if opt.mode == "auto" else opt.mode
        if mode == "layout" and detect_mode(pdf, opt.watermark_sigs) == "image":
            opt.emit("  未检测到文字层，精确版面无可重建文字 → 自动切换「原样保真」。")
            mode = "image"
        if mode not in ("layout", "editable", "image"):
            raise ValueError(f"未知模式：{mode}")
        res.mode = mode
        opt.emit(f"开始：{os.path.basename(src)}  页数={len(pdf)}  模式={mode}"
                 + (f"  DPI={opt.dpi}" if mode == "image" else ""))
        if mode == "image" and opt.mode == "auto":
            opt.emit("  未检测到文字层（扫描件/纯图片 PDF）→ 自动切换「原样保真」："
                     "每页为高清图片，视觉一致但不可编辑；本工具不含 OCR。")
        if mode == "layout":
            opt.emit("  精确版面：页面尺寸/字号/行距/缩进/坐标按 PDF 还原，"
                     "文字可编辑；代价是每行独立段落，二次改写体验较弱。")
        if mode == "layout":
            _convert_layout(pdf, dst, opt, res)
        elif mode == "editable":
            _convert_editable(pdf, dst, opt, res)
        else:
            _convert_image(pdf, dst, opt, res)
        res.output = os.path.abspath(dst)
        res.ok = True
        opt.tick(len(pdf), len(pdf), "完成")
        opt.emit(res.summary())
    except Exception as e:
        res.error = f"{type(e).__name__}: {e}"
        opt.emit(res.summary())
    finally:
        if pdf is not None:
            pdf.close()
        res.seconds = time.time() - t0
    return res


def collect_inputs(paths: Iterable[str], recursive: bool = False) -> list[str]:
    found: list[str] = []
    for p in paths:
        p = os.path.abspath(p)
        if os.path.isfile(p) and p.lower().endswith(".pdf"):
            found.append(p)
        elif os.path.isdir(p):
            it = os.walk(p) if recursive else [(p, [], os.listdir(p))]
            for root, _dirs, files in it:
                for f in files:
                    if f.lower().endswith(".pdf"):
                        found.append(os.path.join(root, f))
        else:
            raise FileNotFoundError(f"路径不存在或不是 PDF：{p}")
    # 去重、稳定排序
    return sorted(dict.fromkeys(found))


def convert_batch(files: Iterable[str], outdir: str | None,
                  opt: Options | None = None) -> list[Result]:
    opt = opt or Options()
    files = list(files)
    results = []
    for f in files:
        dst = os.path.join(outdir, os.path.splitext(os.path.basename(f))[0] + ".docx") \
            if outdir else None
        results.append(convert_pdf(f, dst, opt))
    return results


# ----------------------------------------------------------------------------
# CLI
# ----------------------------------------------------------------------------
def build_parser(advanced: bool = False) -> argparse.ArgumentParser:
    """常用参数直接可见；调参/对照用的开关默认从 --help 隐藏，但功能保留。"""
    H = (lambda s: s) if advanced else (lambda s: argparse.SUPPRESS)
    ap = argparse.ArgumentParser(
        prog="pdf2word",
        description="本地离线 PDF 转 Word（不联网、不上传，默认尽量还原原样）。"
                    "默认参数已按最佳还原效果调好；--advanced-help 查看调参开关。")
    ap.add_argument("inputs", nargs="+", help="PDF 文件或目录")
    ap.add_argument("-o", "--output", help="输出 .docx 路径或输出目录（默认与源 PDF 同目录）")
    ap.add_argument("--mode", choices=["auto", "layout", "editable", "image"], default="auto",
                    help="auto=还原原样(默认，扫描件自动转整页图片) layout=精确版面 "
                         "editable=方便改写 image=整页图片(不可编辑)")
    ap.add_argument("--password", default="", help="加密 PDF 口令")
    ap.add_argument("--recursive", action="store_true", help="目录输入时递归子目录")

    g = (ap.add_argument_group("高级选项（默认已调好，一般无需改动）")
         if advanced else ap)
    g.add_argument("--dpi", type=int, default=150, help=H("整页图片渲染 DPI，默认 150"))
    g.add_argument("--columns", choices=["auto", "1", "2"], default="auto",
                   help=H("阅读顺序：auto=自动检测双栏(默认) 1=单栏 2=强制双栏"))
    g.add_argument("--no-tables", action="store_true", help=H("不识别表格"))
    g.add_argument("--keep-false-tables", action="store_true",
                   help=H("保留文字框被误并成网格的假表格（对照用）"))
    g.add_argument("--no-text-boxes", action="store_true",
                   help=H("不把 PDF 文字框还原成 Word 字符边框"))
    g.add_argument("--no-images", action="store_true", help=H("不提取内嵌图片"))
    g.add_argument("--keep-watermark", action="store_true",
                   help=H("保留旋转/跨页重复的水印文字（默认自动过滤）"))
    g.add_argument("--no-shading", action="store_true",
                   help=H("不还原 PDF 浅色底纹（默认还原为 Word 单元格/字符底纹）"))
    g.add_argument("--keep-header-footer", action="store_true", help=H("保留页眉页脚"))
    g.add_argument("--no-exact-style", action="store_true",
                   help=H("editable 模式关闭精确字号/行距/缩进"))
    g.add_argument("--drop-hf-in-layout", action="store_true",
                   help=H("layout 模式也过滤页眉页脚"))
    g.add_argument("--no-page-break", action="store_true", help=H("不按 PDF 页插入分页符"))
    return ap


def main(argv: list[str] | None = None) -> int:
    if argv is None:
        argv = sys.argv[1:]
    if "--advanced-help" in argv:
        build_parser(advanced=True).print_help()
        return 0
    a = build_parser(advanced=False).parse_args(argv)

    opt = Options(mode=a.mode, dpi=max(72, min(a.dpi, 600)), columns=a.columns,
                  password=a.password, detect_tables=not a.no_tables,
                  filter_false_tables=not a.keep_false_tables,
                  keep_text_boxes=not a.no_text_boxes,
                  keep_images=not a.no_images,
                  drop_watermark=not a.keep_watermark,
                  keep_shading=not a.no_shading,
                  drop_header_footer=not a.keep_header_footer,
                  keep_page_breaks=not a.no_page_break,
                  exact_style=not a.no_exact_style,
                  layout_keep_hf=not a.drop_hf_in_layout)
    try:
        files = collect_inputs(a.inputs, a.recursive)
    except Exception as e:
        print(f"输入错误：{e}")
        return 2
    if not files:
        print("未找到任何 PDF 文件")
        return 2
    outdir = a.output if (a.output and (os.path.isdir(a.output) or len(files) > 1)) else None
    single_dst = a.output if (a.output and len(files) == 1 and not os.path.isdir(a.output)
                              and a.output.lower().endswith(".docx")) else None
    if len(files) == 1 and single_dst:
        rs = [convert_pdf(files[0], single_dst, opt)]
    else:
        if a.output and not outdir:
            outdir = a.output
            os.makedirs(outdir, exist_ok=True)
        rs = convert_batch(files, outdir, opt)
    ok = sum(1 for r in rs if r.ok)
    print(f"\n共 {len(rs)} 个文件，成功 {ok}，失败 {len(rs) - ok}")
    return 0 if ok == len(rs) else 1


if __name__ == "__main__":
    raise SystemExit(main())
