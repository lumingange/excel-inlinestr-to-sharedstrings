#!/usr/bin/env python3
"""ExcelFastFix GUI (Tkinter) for macOS.

Uses the shared conversion core in cli/excel_fast_fix.py. Built into a .app
with PyInstaller by .github/workflows/build-macos.yml.
"""

import os
import queue
import sys
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

HERE = os.path.dirname(os.path.abspath(__file__))
for _p in (os.path.join(HERE, "..", "cli"), os.path.join(HERE, "cli")):
    _p = os.path.normpath(_p)
    if os.path.isdir(_p) and _p not in sys.path:
        sys.path.insert(0, _p)

import excel_fast_fix as core  # noqa: E402


class ExcelFastFixApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel 快速修复")
        self.root.geometry("880x660")
        self.root.minsize(760, 560)
        self.files = []
        self.folder = None
        self.working = False
        self.q = queue.Queue()

        self.out_var = tk.StringVar()
        self.keep_tree_var = tk.BooleanVar(value=True)
        self.overwrite_var = tk.BooleanVar(value=False)
        self.unmerge_var = tk.BooleanVar(value=False)
        self.trim_var = tk.BooleanVar(value=False)
        self.skip_var = tk.StringVar(value="0")
        self.selection_var = tk.StringVar(value="未选择文件或文件夹")
        self.status_var = tk.StringVar(value="就绪")

        self._build_ui()
        self._poll_queue()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

    # ------------------------------------------------------------------ UI
    def _build_ui(self):
        style = ttk.Style()
        try:
            style.theme_use("aqua")
        except tk.TclError:
            pass
        style.configure("Title.TLabel", font=("", 22, "bold"))
        style.configure("Sub.TLabel", foreground="#666666")
        style.configure("Status.TLabel", foreground="#666666")

        main = ttk.Frame(self.root, padding=16)
        main.pack(fill=tk.BOTH, expand=True)
        main.columnconfigure(0, weight=1)
        main.rowconfigure(6, weight=1)

        ttk.Label(main, text="Excel 快速修复", style="Title.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(
            main,
            text="把 Excel 中 inlineStr（内联字符串）转成 sharedStrings，解决 memoQ 导入后字数为 0 的问题",
            style="Sub.TLabel",
        ).grid(row=1, column=0, sticky="w", pady=(2, 10))

        src = ttk.LabelFrame(main, text="源文件 / 文件夹", padding=10)
        src.grid(row=2, column=0, sticky="ew", pady=(0, 10))
        src.columnconfigure(0, weight=1)
        row = ttk.Frame(src)
        row.grid(row=0, column=0, sticky="w")
        ttk.Button(row, text="选择文件夹", command=self.pick_folder).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(row, text="选择文件", command=self.pick_files).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(row, text="清空", command=self.clear_selection).pack(side=tk.LEFT)
        ttk.Label(src, textvariable=self.selection_var, style="Sub.TLabel", wraplength=800).grid(
            row=1, column=0, sticky="w", pady=(8, 0)
        )

        out = ttk.Frame(main)
        out.grid(row=3, column=0, sticky="ew", pady=(0, 8))
        out.columnconfigure(1, weight=1)
        ttk.Label(out, text="输出目录").grid(row=0, column=0, sticky="w", padx=(0, 8))
        ttk.Entry(out, textvariable=self.out_var).grid(row=0, column=1, sticky="ew")
        ttk.Button(out, text="浏览", command=self.pick_out).grid(row=0, column=2, padx=(8, 0))

        opts = ttk.LabelFrame(main, text="选项", padding=10)
        opts.grid(row=4, column=0, sticky="ew", pady=(0, 8))
        ttk.Checkbutton(opts, text="保留原有子文件夹结构", variable=self.keep_tree_var).grid(
            row=0, column=0, sticky="w", padx=(0, 24)
        )
        ttk.Checkbutton(opts, text="覆盖已存在的输出文件", variable=self.overwrite_var).grid(
            row=0, column=1, sticky="w", padx=(0, 24)
        )
        ttk.Checkbutton(opts, text="取消合并单元格并填充值", variable=self.unmerge_var).grid(
            row=1, column=0, sticky="w", padx=(0, 24), pady=(6, 0)
        )
        ttk.Checkbutton(opts, text="删除顶部空白行（使标题行置顶）", variable=self.trim_var).grid(
            row=1, column=1, sticky="w", padx=(0, 24), pady=(6, 0)
        )
        skipbox = ttk.Frame(opts)
        skipbox.grid(row=1, column=2, sticky="w", pady=(6, 0))
        ttk.Label(skipbox, text="跳过顶部前").pack(side=tk.LEFT)
        self.skip_spin = ttk.Spinbox(skipbox, from_=0, to=100, width=5, textvariable=self.skip_var)
        self.skip_spin.pack(side=tk.LEFT, padx=4)
        ttk.Label(skipbox, text="行").pack(side=tk.LEFT)

        run_row = ttk.Frame(main)
        run_row.grid(row=5, column=0, sticky="ew", pady=(0, 8))
        self.start_btn = ttk.Button(run_row, text="开始处理", command=self.start)
        self.start_btn.pack(side=tk.LEFT)
        ttk.Label(run_row, textvariable=self.status_var, style="Status.TLabel").pack(
            side=tk.LEFT, padx=(12, 0)
        )

        self.progress = ttk.Progressbar(main, mode="determinate")
        self.progress.grid(row=6, column=0, sticky="ew", pady=(0, 8))

        self.log = scrolledtext.ScrolledText(main, height=16, state="disabled", wrap="word")
        self.log.grid(row=7, column=0, sticky="nsew")
        main.rowconfigure(7, weight=1)

        # 选项区第三列允许伸缩
        opts.columnconfigure(2, weight=1)

    # ------------------------------------------------------------- selection
    def pick_folder(self):
        d = filedialog.askdirectory(title="选择要处理的文件夹（含子文件夹）")
        if not d:
            return
        self.folder = os.path.normpath(d)
        self.files = []
        self.selection_var.set("已选文件夹：" + self.folder)

    def pick_files(self):
        paths = filedialog.askopenfilenames(
            title="选择要处理的 Excel 文件（可多选）",
            filetypes=[("Excel 文件", "*.xlsx *.xlsm *.xls *.xlsb"), ("所有文件", "*.*")],
        )
        if not paths:
            return
        self.folder = None
        self.files = [os.path.normpath(p) for p in paths]
        self.selection_var.set("已选文件：%d 个" % len(self.files))

    def clear_selection(self):
        self.files = []
        self.folder = None
        self.selection_var.set("未选择文件或文件夹")

    def pick_out(self):
        d = filedialog.askdirectory(title="选择输出目录（建议与源目录分开）")
        if d:
            self.out_var.set(os.path.normpath(d))

    # ----------------------------------------------------------------- start
    def start(self):
        if self.working:
            return
        try:
            skip = int(str(self.skip_var.get()).strip() or "0")
        except ValueError:
            messagebox.showwarning("提示", "「跳过顶部前 N 行」必须是非负整数。")
            return
        if skip < 0:
            messagebox.showwarning("提示", "「跳过顶部前 N 行」必须是非负整数。")
            return
        if not self.files and not self.folder:
            messagebox.showwarning("提示", "请先选择要处理的 Excel 文件或文件夹。")
            return
        out = self.out_var.get().strip()
        if not out:
            messagebox.showwarning("提示", "请选择输出目录。")
            return
        out = os.path.abspath(out)
        try:
            os.makedirs(out, exist_ok=True)
        except Exception as exc:
            messagebox.showerror("错误", "无法创建输出目录：%s" % exc)
            return

        opts = core.ConvertOptions(
            unmerge_fill=bool(self.unmerge_var.get()),
            trim_top_empty=bool(self.trim_var.get()),
            skip_top_rows=skip,
        )

        items = []
        try:
            if self.folder:
                items = core.collect_files(self.folder, out)
            else:
                for f in self.files:
                    items.append((os.path.abspath(f), os.path.basename(f)))
        except Exception as exc:
            messagebox.showerror("错误", "收集文件失败：%s" % exc)
            return

        if not items:
            self._append_log("未找到 Excel 文件。")
            self.status_var.set("没有可处理的文件")
            return

        keep_tree = bool(self.keep_tree_var.get())
        overwrite = bool(self.overwrite_var.get())
        self._clear_log()
        self._append_log("输出：" + out)
        self._append_log("待处理：%d 个文件" % len(items))
        self._append_log("-" * 48)
        self.progress.configure(maximum=len(items), value=0)
        self.status_var.set("正在处理…")
        self.start_btn.configure(state="disabled")
        self.working = True
        t = threading.Thread(
            target=self._worker,
            args=(items, out, opts, keep_tree, overwrite),
            daemon=True,
        )
        t.start()

    def _worker(self, items, out, opts, keep_tree, overwrite):
        t0 = time.time()
        ok = fail = skip = 0
        total = len(items)
        try:
            for i, (src, rel) in enumerate(items, 1):
                target = os.path.join(out, os.path.basename(src)) if not keep_tree else os.path.join(out, rel)
                if os.path.abspath(src) == os.path.abspath(target):
                    skip += 1
                    self.q.put(("log", "跳过（源=输出）：" + rel))
                elif os.path.exists(target) and not overwrite:
                    skip += 1
                    self.q.put(("log", "跳过（已存在，勾选“覆盖已存在的输出文件”可重做）：" + rel))
                else:
                    st = time.time()
                    try:
                        good, msg = core.convert_file(src, target, opts)
                    except Exception as exc:
                        good, msg = False, "异常：%s" % exc
                    dt = time.time() - st
                    if good:
                        ok += 1
                        self.q.put(("log", "✓ %s   %.2fs   %s" % (rel, dt, msg)))
                    else:
                        fail += 1
                        self.q.put(("log", "✗ %s — %s" % (rel, msg)))
                self.q.put(("progress", (i, total)))
        except Exception as exc:
            self.q.put(("log", "处理异常：%s" % exc))
        self.q.put(("done", (ok, fail, skip, time.time() - t0)))

    # --------------------------------------------------------------- logging
    def _append_log(self, text):
        self.log.configure(state="normal")
        self.log.insert(tk.END, text + "\n")
        self.log.see(tk.END)
        self.log.configure(state="disabled")

    def _clear_log(self):
        self.log.configure(state="normal")
        self.log.delete("1.0", tk.END)
        self.log.configure(state="disabled")

    def _poll_queue(self):
        try:
            while True:
                kind, val = self.q.get_nowait()
                if kind == "log":
                    self._append_log(val)
                elif kind == "progress":
                    self.progress.configure(value=val[0])
                elif kind == "done":
                    ok, fail, skip, dt = val
                    self._append_log("-" * 48)
                    self._append_log(
                        "完成：成功 %d，失败 %d，跳过 %d（%.2fs）" % (ok, fail, skip, dt)
                    )
                    self.status_var.set("完成：成功 %d，失败 %d，跳过 %d" % (ok, fail, skip))
                    self.start_btn.configure(state="normal")
                    self.working = False
        except queue.Empty:
            pass
        self.root.after(100, self._poll_queue)

    def _on_close(self):
        if self.working:
            if not messagebox.askokcancel("退出", "正在处理文件，确定要退出吗？"):
                return
        self.root.destroy()


def main():
    root = tk.Tk()
    ExcelFastFixApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
