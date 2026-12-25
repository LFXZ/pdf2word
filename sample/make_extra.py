# -*- coding: utf-8 -*-
"""补充测试样本：扫描件（无文字层）、批量输入目录、多页性能样本。"""
import os
import shutil
import fitz

BASE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(BASE)
DEMO = os.path.join(BASE, "sample_demo.pdf")
SCAN = os.path.join(BASE, "scanned.pdf")
BATCH = os.path.join(BASE, "batch")
BIG = os.path.join(BASE, "many_pages.pdf")


def make():
    src = fitz.open(DEMO)
    # 1) 纯图片（模拟扫描件）：无文字层
    scan = fitz.open()
    for p in src:
        pix = p.get_pixmap(dpi=120, alpha=False)
        np = scan.new_page(width=p.rect.width, height=p.rect.height)
        np.insert_image(np.rect, pixmap=pix)
    scan.save(SCAN, deflate=True)
    scan.close()

    # 2) 批量目录
    os.makedirs(BATCH, exist_ok=True)
    shutil.copyfile(DEMO, os.path.join(BATCH, "text_book.pdf"))
    shutil.copyfile(SCAN, os.path.join(BATCH, "scanned_book.pdf"))

    # 3) 50 页性能样本
    big = fitz.open()
    for _ in range(25):
        big.insert_pdf(src)
    big.save(BIG, deflate=True)
    big.close()
    src.close()
    for f in (SCAN, BIG):
        print(f, os.path.getsize(f) // 1024, "KB")


if __name__ == "__main__":
    make()
