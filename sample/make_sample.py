# -*- coding: utf-8 -*-
"""生成用于自测的中文 PDF：标题、正文、表格、图片、页眉页脚、双页。"""
import os
import fitz

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sample_demo.pdf")
CJK = "china-s"


def text(page, x, y, s, size=11, font=CJK, color=(0, 0, 0)):
    page.insert_text((x, y), s, fontsize=size, fontname=font, color=color,
                     fontfile=None, overlay=True)


def build():
    doc = fitz.open()
    for pno in range(2):
        page = doc.new_page(width=595, height=842)  # A4 pt
        # 页眉 / 页脚
        text(page, 60, 40, "本地离线 PDF 转换测试文档", 8, color=(0.4, 0.4, 0.4))
        text(page, 280, 810, f"— {pno + 1} —", 8, color=(0.4, 0.4, 0.4))

        text(page, 60, 100, "第一章  数据治理概述", 20)
        text(page, 60, 140, "1.1  什么是数据治理", 15)
        body = [
            "数据治理是对数据资产管理行使权力、控制和决策的活动集合，",
            "其目标在于提升数据价值、降低数据风险并控制数据成本。",
            "本段文字用于验证中文换行合并逻辑是否正确，不应被拆成多个段落。",
        ]
        for i, line in enumerate(body):
            text(page, 60, 175 + i * 20, line, 11)

        text(page, 60, 255, "核心能力对照表", 13)
        # 表格：3 行 x 3 列
        x0, y0, x1, y1 = 60, 270, 535, 350
        for r in range(4):
            y = y0 + r * 20
            page.draw_line((x0, y), (x1, y), width=0.7, color=(0, 0, 0))
        for c, xx in enumerate([60, 230, 400, 535]):
            page.draw_line((xx, y0), (xx, y1), width=0.7, color=(0, 0, 0))
        cells = [["能力域", "关键活动", "交付物"],
                 ["数据质量", "规则定义与监控", "质量报告"],
                 ["元数据", "采集与血缘解析", "数据地图"]]
        for r, row in enumerate(cells):
            for c, val in enumerate(row):
                text(page, [66, 236, 406][c], 285 + r * 20, val, 10)

        text(page, 60, 385, "下图为嵌入式位图，用于验证图片提取：", 11)
        pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 240, 90))
        for yy in range(90):
            for xx in range(240):
                pix.set_pixel(xx, yy, (40 + xx // 2, 120 + yy // 2, 200))
        page.insert_image(fitz.Rect(60, 400, 300, 490), pixmap=pix)

        if pno == 1:
            text(page, 60, 545, "第二页：粗体与标点测试。", 11)
            text(page, 60, 575, "English line one should be joined with the", 11)
            text(page, 60, 595, "next line without losing spaces.", 11)
        else:
            text(page, 60, 545, "第一页结束。", 11)
    doc.save(OUT, deflate=True)
    doc.close()
    return OUT


def probe(path):
    doc = fitz.open(path)
    page = doc[0]
    d = page.get_text("dict")
    print("page keys:", list(d.keys()))
    print("blocks:", len(d["blocks"]))
    for b in d["blocks"][:4]:
        print({k: (v if k not in ("image",) else f"<bytes {len(v)}>") for k, v in b.items()
               if k != "lines"})
        if "lines" in b:
            print("  line0 spans:", b["lines"][0]["spans"][:2])
    for b in d["blocks"]:
        if b["type"] == 1:
            print("IMAGE BLOCK keys:", list(b.keys()), "bbox", b["bbox"], "ext", b.get("ext"))
    try:
        tf = page.find_tables()
        print("tables:", len(tf.tables))
        for t in tf.tables:
            print("  bbox", t.bbox, "extract", t.extract())
    except Exception as e:
        print("find_tables err:", e)
    print("total chars:", sum(len(p.get_text()) for p in doc))
    doc.close()


if __name__ == "__main__":
    probe(build())
    print("saved:", OUT)
