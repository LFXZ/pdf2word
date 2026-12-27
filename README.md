# pdf2word

本地离线 PDF 转 Word 工具：默认尽量还原 PDF 原版式（页面尺寸、坐标、字号、行距、表格、文字框、斜线表头、底纹），文字仍可编辑。全程不联网、不上传文件、不含 OCR。

## 特性

- **版式优先**：`layout` 模式按 PDF 坐标逐行还原，段落位置误差实测 ≤1pt，页面尺寸/边距与原件一致
- **表格**：逐格还原左/居中/右对齐、原始列宽、行高（`AT_LEAST` 不压字）、整表居中、斜线表头（`w:tl2br`）、单元格底纹
- **文字框**：教材里给关键词加的黑框还原为 Word 字符边框；文字框误并成的假表格自动剔除，逐格矩形画法的真表格不误杀
- **自动清理**：旋转/平铺/跨页重复水印、页眉页脚、Wingdings 项目符号（转 `●`）
- **图片与底纹**：内嵌图片（含表格内图片）保留；浅灰/浅黄底纹写为字符/单元格底纹
- **三种方式**：精确版面（可编辑）/ 段落重排（易改写）/ 整页图片（扫描件回退，无 OCR 时自动启用）
- **入口**：tkinter 图形界面、命令行、拖拽 bat

## 转换方式

| 方式 | 说明 |
| --- | --- |
| 还原原样 `auto`（默认） | 有文字层 → `layout` 精确版面；无文字层扫描件 → `image` 整页图片 |
| 方便二次编辑 `editable` | 同段文字合并成段落，二次改写方便，版面会重排；自动过滤页眉页脚 |
| 整页图片 `image` | 每页高清图，100% 视觉一致，不可编辑 |

## 环境与安装

- Python 3.10+（开发用 3.11）
- 依赖：`PyMuPDF`、`python-docx`；图形界面用 Python 自带 `tkinter`
- 安装：`pip install pymupdf python-docx`

## 使用

1. **图形界面**：双击 `启动图形界面.bat`（bat 会自动找一个同时能导入 `fitz` 和 `docx` 的 Python：先看同目录的 `python_path.txt`，再看 PATH 里的 `python`/`pythonw`/`py`；找不到时把 Python 路径写进 `python_path.txt` 即可，该文件不随仓库提交）
2. **拖拽批量**：把一个或多个 PDF 拖到 `命令行转换.bat` 上，结果输出到源 PDF 同目录
3. **命令行**：

```bash
python converter.py input.pdf                 # 默认：还原原样，输出同名 .docx
python converter.py a.pdf b.pdf -o out/       # 批量输出到目录
python converter.py a.pdf --mode editable
python converter.py --help                    # 常用参数（5 个）
python converter.py --advanced-help           # 调试/调参开关（一般无需改动）
```

命令行常用参数：`-o/--output`、`--mode`、`--password`、`--recursive`。其余还原参数（表格、文字框、水印、底纹、页眉页脚、底纹等）默认全部开启，收敛在 `Options` 的默认值里。

## 项目结构

```
pdf2word/
├─ converter.py          # 转换引擎 + CLI（v1.8.0）
├─ app.py                # tkinter 图形界面
├─ 启动图形界面.bat / 命令行转换.bat / 调试启动.bat
└─ sample/
   ├─ make_*.py          # 生成合成测试 PDF
   ├─ verify*.py         # 回归校验脚本
   ├─ gui_smoke.py       # GUI 端到端冒烟
   ├─ run_tests.py       # 一键重建样例输出并跑全部离线回归
   └─ *.pdf              # 合成样例（非真实教材）
```

## 自测

```bash
python sample/run_tests.py
```

会先用合成 PDF 重建 `sample/out/` 输出，再跑 `verify*.py` 与 `gui_smoke.py`。真实教材 PDF 的核对脚本依赖个人文件，未包含在仓库中。

## 已知限制

- 不含 OCR：扫描件 / 纯图片 PDF 只能走 `image` 模式（整页图片），不可编辑
- `image` 模式逐像素渲染，水印会保留；`layout` 模式按原样保留页眉页脚
- PDF 内嵌字体由系统字体替换，极端字形可能与原件有细微差异
- 整段文字框可能被拆成多个带框 run；少量浅色块未着色
