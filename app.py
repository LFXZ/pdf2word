# -*- coding: utf-8 -*-
"""pdf2word 图形界面：纯本地 tkinter，后台线程转换，不联网。

界面只保留「选文件 / 输出目录 / 转换方式」三件事；
表格、文字框、斜线表头、底纹、水印、页眉页脚、精确定位等还原参数
统一按 converter.Options 的最佳默认值固定，不再暴露给用户选择。
"""
from __future__ import annotations

import os
import queue
import threading
import tkinter as tk
from dataclasses import replace
from tkinter import filedialog, messagebox, ttk

from converter import Options, Result, __version__, collect_inputs, convert_pdf

BG = "#1b1d21"
PANEL = "#24272c"
FIELD = "#2b2f36"
FG = "#e8eaed"
MUTED = "#9aa0a6"
ACC = "#3b7ddd"
OK = "#5ac47c"
ERR = "#f07171"
FONT = ("Microsoft YaHei UI", 10)
FONT_S = ("Microsoft YaHei UI", 9)

MODE_LABEL = {
    "auto": "还原原样（推荐）",
    "layout": "还原原样（推荐）",
    "editable": "方便二次编辑",
    "image": "整页图片",
}


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"PDF → Word  本地离线转换  v{__version__}")
        self.geometry("860x760")
        self.minsize(740, 620)
        self.configure(bg=BG)
        self._files: list[str] = []
        self._queue: queue.Queue = queue.Queue()
        self._cancel = threading.Event()
        self._running = False
        self._results: list[Result] = []
        self._last_outdir: str | None = None
        self._adv_shown = False
        self._build_style()
        self._build_ui()
        self.after(100, self._poll)
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ------------------------------------------------------------------ UI
    def _build_style(self):
        s = ttk.Style(self)
        s.theme_use("clam")
        s.configure(".", background=BG, foreground=FG, fieldbackground=FIELD,
                    bordercolor=PANEL, font=FONT)
        s.configure("TFrame", background=BG)
        s.configure("TLabel", background=BG, foreground=FG)
        s.configure("Muted.TLabel", background=BG, foreground=MUTED, font=FONT_S)
        s.configure("Title.TLabel", background=BG, foreground=FG,
                    font=("Microsoft YaHei UI", 15, "bold"))
        s.configure("TLabelframe", background=BG, bordercolor="#3a3f46")
        s.configure("TLabelframe.Label", background=BG, foreground=ACC, font=FONT)
        s.configure("TButton", background=FIELD, foreground=FG,
                    bordercolor="#41464e", padding=6)
        s.map("TButton", background=[("active", "#39424e"), ("disabled", "#2a2d32")],
              foreground=[("disabled", MUTED)])
        s.configure("Accent.TButton", background=ACC, foreground="#ffffff",
                    bordercolor=ACC, padding=7, font=("Microsoft YaHei UI", 10, "bold"))
        s.map("Accent.TButton", background=[("active", "#4d8ce8"), ("disabled", "#2c4a7a")])
        s.configure("TRadiobutton", background=BG, foreground=FG)
        s.configure("TCheckbutton", background=BG, foreground=FG)
        s.map("TRadiobutton", background=[("active", BG)])
        s.map("TCheckbutton", background=[("active", BG)])
        s.configure("TEntry", fieldbackground=FIELD, foreground=FG, insertcolor=FG)
        s.configure("TSpinbox", fieldbackground=FIELD, foreground=FG,
                    buttonbackground=FIELD, arrowcolor=FG)
        s.configure("TCombobox", fieldbackground=FIELD, foreground=FG,
                    background=FIELD, arrowcolor=FG)
        s.configure("Horizontal.TProgressbar", background=ACC, troughcolor=FIELD,
                    bordercolor=PANEL, thickness=14)

    def _build_ui(self):
        root = ttk.Frame(self, padding=16)
        root.pack(fill="both", expand=True)

        header = ttk.Frame(root)
        header.pack(fill="x", pady=(0, 8))
        ttk.Label(header, text="PDF → Word", style="Title.TLabel").pack(side="left")
        ttk.Label(header, text="  全本地运行 · 不联网 · 尽量还原 PDF 原样",
                  style="Muted.TLabel").pack(side="left", pady=6)

        # 文件列表
        lf = ttk.LabelFrame(root, text=" 待转换文件 ", padding=10)
        lf.pack(fill="both", expand=False)
        listrow = ttk.Frame(lf)
        listrow.pack(fill="both", expand=True)
        self.lst = tk.Listbox(listrow, height=4, selectmode="extended", activestyle="none",
                              bg=FIELD, fg=FG, selectbackground=ACC, selectforeground="#fff",
                              highlightthickness=0, borderwidth=0, font=FONT_S)
        sb = ttk.Scrollbar(listrow, orient="vertical", command=self.lst.yview)
        self.lst.configure(yscrollcommand=sb.set)
        self.lst.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        btns = ttk.Frame(lf)
        btns.pack(fill="x", pady=(8, 0))
        self.b_add = ttk.Button(btns, text="添加 PDF", command=self.add_files)
        self.b_add.pack(side="left")
        self.b_dir = ttk.Button(btns, text="添加文件夹（含子目录）", command=self.add_dir)
        self.b_dir.pack(side="left", padx=6)
        self.b_del = ttk.Button(btns, text="移除选中", command=self.remove_selected)
        self.b_del.pack(side="left")
        self.b_clr = ttk.Button(btns, text="清空", command=self.clear_files)
        self.b_clr.pack(side="left", padx=6)
        self.lbl_count = ttk.Label(btns, text="0 个文件", style="Muted.TLabel")
        self.lbl_count.pack(side="right")

        # 输出目录
        of = ttk.Frame(root)
        of.pack(fill="x", pady=(8, 0))
        ttk.Label(of, text="输出目录：").pack(side="left")
        self.v_out = tk.StringVar()
        ttk.Entry(of, textvariable=self.v_out).pack(side="left", fill="x", expand=True, padx=8)
        ttk.Button(of, text="浏览…", command=self.pick_out).pack(side="left")
        ttk.Label(root, text="留空 = 输出到各自源 PDF 所在目录，同名 .docx",
                  style="Muted.TLabel").pack(anchor="w", pady=(2, 0))

        # 转换方式：唯一需要用户选的东西
        mf = ttk.LabelFrame(root, text=" 转换方式 ", padding=10)
        mf.pack(fill="x", pady=(8, 0))
        mrow = ttk.Frame(mf)
        mrow.pack(fill="x")
        self.v_mode = tk.StringVar(value="auto")
        for val, txt in (("auto", "还原原样（推荐）"),
                         ("editable", "方便二次编辑"),
                         ("image", "整页图片（不可编辑）")):
            ttk.Radiobutton(mrow, text=txt, value=val, variable=self.v_mode).pack(
                side="left", padx=(0, 22))
        ttk.Label(mf, text=(
            "默认按 PDF 的页面尺寸、坐标、字号、表格、文字框、斜线表头、底纹逐项还原，文字可编辑；\n"
            "扫描件自动改用整页图片。水印、假表格、页眉页脚自动处理，无需设置。"),
            style="Muted.TLabel", wraplength=780, justify="left").pack(anchor="w", pady=(8, 0))
        ttk.Label(mf, text=(
            "「方便二次编辑」合并段落更好改写，但版面会重排；「整页图片」100% 视觉一致但不可编辑。"),
            style="Muted.TLabel", wraplength=780, justify="left").pack(anchor="w", pady=(2, 0))

        # 高级设置：默认收起，仅极少数场景需要
        advbar = ttk.Frame(root)
        advbar.pack(fill="x", pady=(8, 0))
        self.b_adv = ttk.Button(advbar, text="更多设置（一般用不到） ▸",
                                command=self._toggle_adv)
        self.b_adv.pack(side="left")
        ttk.Label(advbar, text="仅加密 PDF / 扫描件清晰度 / 需要保留水印时展开",
                  style="Muted.TLabel").pack(side="left", padx=10)
        self.adv = ttk.Frame(root, padding=(10, 8))
        ar = ttk.Frame(self.adv)
        ar.pack(fill="x")
        ttk.Label(ar, text="加密 PDF 口令：").pack(side="left")
        self.v_pwd = tk.StringVar()
        ttk.Entry(ar, textvariable=self.v_pwd, show="*", width=14).pack(side="left", padx=(0, 18))
        ttk.Label(ar, text="扫描件图片清晰度 DPI：").pack(side="left")
        self.v_dpi = tk.StringVar(value="150")
        ttk.Spinbox(ar, from_=72, to=600, increment=30, width=6,
                    textvariable=self.v_dpi).pack(side="left", padx=(0, 18))
        self.v_keep_watermark = tk.BooleanVar(value=False)
        ttk.Checkbutton(ar, text="保留 PDF 水印（默认自动剔除）",
                        variable=self.v_keep_watermark).pack(side="left")

        # 操作
        self.af = ttk.Frame(root)
        af = self.af
        af.pack(fill="x", pady=(10, 6))
        self.b_run = ttk.Button(af, text="开始转换", style="Accent.TButton", command=self.start)
        self.b_run.pack(side="left")
        self.b_stop = ttk.Button(af, text="取消", command=self.stop, state="disabled")
        self.b_stop.pack(side="left", padx=8)
        self.b_open = ttk.Button(af, text="打开输出目录", command=self.open_out)
        self.b_open.pack(side="left")
        self.bar = ttk.Progressbar(af, mode="determinate", maximum=100)
        self.bar.pack(side="left", fill="x", expand=True, padx=(14, 0))
        self.lbl_status = ttk.Label(root, text="就绪", style="Muted.TLabel")
        self.lbl_status.pack(anchor="w")

        # 日志
        logf = ttk.LabelFrame(root, text=" 运行日志 ", padding=6)
        logf.pack(fill="both", expand=True, pady=(6, 0))
        self.txt = tk.Text(logf, height=5, bg="#15171a", fg=FG, font=("Consolas", 9),
                           insertbackground=FG, highlightthickness=0, borderwidth=0,
                           wrap="word")
        tsb = ttk.Scrollbar(logf, orient="vertical", command=self.txt.yview)
        self.txt.configure(yscrollcommand=tsb.set, state="disabled")
        self.txt.pack(side="left", fill="both", expand=True)
        tsb.pack(side="right", fill="y")
        self.txt.tag_config("ok", foreground=OK)
        self.txt.tag_config("err", foreground=ERR)
        self.txt.tag_config("acc", foreground="#7db2ff")
        self.txt.tag_config("dim", foreground=MUTED)
        self._log("提示：可直接把多个 PDF 拖到「命令行转换.bat」上批量处理。", "dim")

    def _toggle_adv(self):
        self._adv_shown = not self._adv_shown
        if self._adv_shown:
            # before= 保证面板紧跟「更多设置」按钮，而不是排到日志区之后
            self.adv.pack(fill="x", pady=(4, 0), before=self.af)
            self.b_adv.configure(text="收起设置 ▾")
        else:
            self.adv.pack_forget()
            self.b_adv.configure(text="更多设置（一般用不到） ▸")

    # ------------------------------------------------------------- 文件操作
    def _refresh(self):
        self.lst.delete(0, "end")
        for f in self._files:
            self.lst.insert("end", f)
        self.lbl_count.configure(text=f"{len(self._files)} 个文件")

    def add_files(self):
        fs = filedialog.askopenfilenames(title="选择 PDF 文件",
                                         filetypes=[("PDF 文件", "*.pdf"), ("所有文件", "*.*")])
        for f in fs:
            if f.lower().endswith(".pdf") and f not in self._files:
                self._files.append(os.path.abspath(f))
        self._refresh()

    def add_dir(self):
        d = filedialog.askdirectory(title="选择包含 PDF 的文件夹")
        if not d:
            return
        try:
            found = collect_inputs([d], recursive=True)
        except Exception as e:
            messagebox.showerror("错误", str(e))
            return
        for f in found:
            if f not in self._files:
                self._files.append(f)
        self._log(f"从文件夹加入 {len(found)} 个 PDF：{d}", "dim")
        self._refresh()

    def remove_selected(self):
        for i in reversed(self.lst.curselection()):
            del self._files[i]
        self._refresh()

    def clear_files(self):
        self._files.clear()
        self._refresh()

    def pick_out(self):
        d = filedialog.askdirectory(title="选择输出目录")
        if d:
            self.v_out.set(d)

    def open_out(self):
        d = self.v_out.get().strip()
        if not d:
            d = self._last_outdir or (os.path.dirname(self._files[0]) if self._files else "")
        if d and os.path.isdir(d):
            os.startfile(d)
        else:
            messagebox.showinfo("提示", "输出目录尚不存在，请先完成一次转换。")

    # ------------------------------------------------------------- 日志
    def _log(self, msg: str, tag: str | None = None):
        if tag is None:
            tag = ("ok" if msg.startswith("[完成]") else
                   "err" if msg.startswith("[失败]") else
                   "acc" if msg.startswith("开始：") else "dim")
        self.txt.configure(state="normal")
        self.txt.insert("end", msg + "\n", tag)
        self.txt.see("end")
        self.txt.configure(state="disabled")

    # ------------------------------------------------------------- 转换
    def _set_running(self, on: bool):
        self._running = on
        state = "disabled" if on else "normal"
        for b in (self.b_add, self.b_dir, self.b_del, self.b_clr, self.b_run, self.b_adv):
            b.configure(state=state)
        self.b_stop.configure(state="normal" if on else "disabled")
        if on:
            self.bar.configure(value=0)

    def start(self):
        if self._running:
            return
        if not self._files:
            messagebox.showwarning("提示", "请先添加 PDF 文件。")
            return
        d = self.v_out.get().strip()
        if d and not os.path.isdir(d):
            try:
                os.makedirs(d, exist_ok=True)
            except Exception as e:
                messagebox.showerror("错误", f"无法创建输出目录：{e}")
                return
        try:
            dpi = max(72, min(600, int(self.v_dpi.get())))
        except ValueError:
            dpi = 150
        # 还原类参数一律使用引擎最佳默认值，界面只覆盖真正需要用户决定的 4 项
        base = Options(mode=self.v_mode.get(), dpi=dpi,
                       password=self.v_pwd.get(),
                       drop_watermark=not self.v_keep_watermark.get(),
                       cancel=self._cancel.is_set)
        self._cancel.clear()
        self._results = []
        self._set_running(True)
        self._log(f"===== 开始批量转换：{len(self._files)} 个文件，"
                  f"方式 {MODE_LABEL.get(base.mode, base.mode)} =====", "acc")
        t = threading.Thread(target=self._worker, args=(list(self._files), d, base), daemon=True)
        t.start()

    def _worker(self, files: list[str], outdir: str, base: Options):
        n = len(files)
        for i, f in enumerate(files):
            if self._cancel.is_set():
                break
            dst = (os.path.join(outdir, os.path.splitext(os.path.basename(f))[0] + ".docx")
                   if outdir else None)
            self._queue.put(("status", f"({i + 1}/{n}) {os.path.basename(f)}"))

            def page_done(cur, total, msg, _i=i, _n=n):
                self._queue.put(("progress", (100 * (_i + cur / max(total, 1)) / _n, msg)))

            opt = replace(base, log=lambda m: self._queue.put(("log", m)),
                          progress=page_done)
            r = convert_pdf(f, dst, opt)
            self._results.append(r)
            self._queue.put(("progress", (100 * (i + 1) / n, "")))
        self._queue.put(("done", None))

    def stop(self):
        if self._running:
            self._cancel.set()
            self.lbl_status.configure(text="正在取消…")
            self._log("已请求取消，当前页处理完后停止。", "err")

    def _poll(self):
        try:
            while True:
                kind, payload = self._queue.get_nowait()
                if kind == "log":
                    self._log(payload)
                elif kind == "status":
                    self.lbl_status.configure(text=payload)
                elif kind == "progress":
                    val, msg = payload
                    self.bar.configure(value=val)
                    if msg:
                        self.lbl_status.configure(text=f"{self.lbl_status.cget('text')}  |  {msg}")
                elif kind == "done":
                    ok = sum(1 for r in self._results if r.ok)
                    bad = len(self._results) - ok
                    self._set_running(False)
                    self.bar.configure(value=100)
                    self.lbl_status.configure(text=f"完成：成功 {ok}，失败 {bad}")
                    self._log(f"===== 全部结束：成功 {ok}，失败 {bad} =====", "acc")
                    if self._results:
                        d = os.path.dirname(self._results[-1].output) if self._results[-1].output else ""
                        if d:
                            self._last_outdir = d
                    messagebox.showinfo("转换完成", f"成功 {ok} 个，失败 {bad} 个。")
        except queue.Empty:
            pass
        self.after(100, self._poll)

    def _on_close(self):
        if self._running and not messagebox.askyesno("确认", "转换仍在进行，确定退出？"):
            return
        self._cancel.set()
        self.destroy()


if __name__ == "__main__":
    try:
        import fitz  # noqa: F401
        from docx import Document  # noqa: F401
    except ImportError as e:
        raise SystemExit(f"缺少依赖：{e}\n请使用 D:\\Software\\miniconda3\\envs\\cdga\\python.exe 运行，"
                         f"并确认已安装 PyMuPDF 与 python-docx。")
    App().mainloop()
