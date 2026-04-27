# -*- coding: utf-8 -*-
"""Tkinter GUI wrapper for Document Preview Merger."""

from __future__ import annotations

import queue
import threading
import traceback
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from doc_preview_merger import run_merge


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Document Preview Merger")
        self.geometry("900x640")
        self.minsize(800, 560)

        self.log_queue: queue.Queue[str] = queue.Queue()
        self.worker: threading.Thread | None = None

        self.root_var = tk.StringVar()
        self.list_var = tk.StringVar()
        self.out_var = tk.StringVar()
        self.dpi_var = tk.StringVar(value="200")
        self.visio_var = tk.StringVar(value="auto")
        self.keep_work_var = tk.BooleanVar(value=False)

        self._build_ui()
        self.after(100, self._drain_log_queue)

    def _build_ui(self):
        pad = {"padx": 8, "pady": 5}
        frame = ttk.Frame(self)
        frame.pack(fill="both", expand=True, padx=10, pady=10)

        ttk.Label(frame, text="親フォルダ").grid(row=0, column=0, sticky="w", **pad)
        ttk.Entry(frame, textvariable=self.root_var).grid(row=0, column=1, sticky="ew", **pad)
        ttk.Button(frame, text="参照", command=self._browse_root).grid(row=0, column=2, **pad)

        ttk.Label(frame, text="document一覧.xlsx/csv").grid(row=1, column=0, sticky="w", **pad)
        ttk.Entry(frame, textvariable=self.list_var).grid(row=1, column=1, sticky="ew", **pad)
        ttk.Button(frame, text="参照", command=self._browse_list).grid(row=1, column=2, **pad)

        ttk.Label(frame, text="出力PDF").grid(row=2, column=0, sticky="w", **pad)
        ttk.Entry(frame, textvariable=self.out_var).grid(row=2, column=1, sticky="ew", **pad)
        ttk.Button(frame, text="保存先", command=self._browse_output).grid(row=2, column=2, **pad)

        options = ttk.Frame(frame)
        options.grid(row=3, column=0, columnspan=3, sticky="ew", **pad)

        ttk.Label(options, text="DPI").pack(side="left")
        ttk.Entry(options, textvariable=self.dpi_var, width=8).pack(side="left", padx=(4, 18))

        ttk.Label(options, text="VSD/VSDX変換").pack(side="left")
        ttk.Combobox(
            options,
            textvariable=self.visio_var,
            values=["auto", "com", "aspose", "skip"],
            width=10,
            state="readonly",
        ).pack(side="left", padx=(4, 18))

        ttk.Checkbutton(options, text="作業フォルダを残す", variable=self.keep_work_var).pack(side="left")

        btns = ttk.Frame(frame)
        btns.grid(row=4, column=0, columnspan=3, sticky="ew", **pad)
        self.run_button = ttk.Button(btns, text="実行", command=self._start)
        self.run_button.pack(side="left")
        ttk.Button(btns, text="ログクリア", command=self._clear_log).pack(side="left", padx=8)

        self.progress = ttk.Progressbar(frame, mode="indeterminate")
        self.progress.grid(row=5, column=0, columnspan=3, sticky="ew", **pad)

        self.log_text = tk.Text(frame, wrap="word", height=24)
        self.log_text.grid(row=6, column=0, columnspan=3, sticky="nsew", **pad)
        yscroll = ttk.Scrollbar(frame, orient="vertical", command=self.log_text.yview)
        yscroll.grid(row=6, column=3, sticky="ns")
        self.log_text.configure(yscrollcommand=yscroll.set)

        frame.columnconfigure(1, weight=1)
        frame.rowconfigure(6, weight=1)

    def _browse_root(self):
        p = filedialog.askdirectory(title="親フォルダを選択")
        if p:
            self.root_var.set(p)

    def _browse_list(self):
        p = filedialog.askopenfilename(
            title="document一覧を選択",
            filetypes=[("Excel/CSV", "*.xlsx *.xlsm *.csv"), ("All files", "*.*")],
        )
        if p:
            self.list_var.set(p)

    def _browse_output(self):
        p = filedialog.asksaveasfilename(
            title="出力PDFを指定",
            defaultextension=".pdf",
            filetypes=[("PDF", "*.pdf")],
        )
        if p:
            self.out_var.set(p)

    def _log(self, msg: str):
        self.log_queue.put(msg)

    def _drain_log_queue(self):
        try:
            while True:
                msg = self.log_queue.get_nowait()
                self.log_text.insert("end", msg + "\n")
                self.log_text.see("end")
        except queue.Empty:
            pass
        self.after(100, self._drain_log_queue)

    def _clear_log(self):
        self.log_text.delete("1.0", "end")

    def _validate(self) -> tuple[Path, Path, Path, int, str, bool] | None:
        root = self.root_var.get().strip()
        lst = self.list_var.get().strip()
        out = self.out_var.get().strip()
        if not root or not lst or not out:
            messagebox.showerror("入力不足", "親フォルダ、document一覧、出力PDFを指定してください。")
            return None
        try:
            dpi = int(self.dpi_var.get().strip())
            if dpi < 72 or dpi > 600:
                raise ValueError
        except Exception:
            messagebox.showerror("DPIエラー", "DPIは72〜600の整数で指定してください。")
            return None
        return Path(root), Path(lst), Path(out), dpi, self.visio_var.get(), self.keep_work_var.get()

    def _start(self):
        values = self._validate()
        if values is None:
            return
        if self.worker and self.worker.is_alive():
            messagebox.showinfo("実行中", "現在処理中です。")
            return
        self.run_button.configure(state="disabled")
        self.progress.start(10)
        self._log("[INFO] 処理を開始します。")

        def worker():
            try:
                pages, errors, _ = run_merge(*values, log=self._log)
                self._log(f"[DONE] 完了。ページ数={pages}, エラー件数={errors}")
                self.after(0, lambda: messagebox.showinfo("完了", f"PDF作成が完了しました。\nページ数: {pages}\nエラー件数: {errors}"))
            except Exception as e:
                self._log(f"[FATAL] {e}")
                self._log(traceback.format_exc())
                self.after(0, lambda: messagebox.showerror("エラー", str(e)))
            finally:
                self.after(0, self._finish)

        self.worker = threading.Thread(target=worker, daemon=True)
        self.worker.start()

    def _finish(self):
        self.progress.stop()
        self.run_button.configure(state="normal")


if __name__ == "__main__":
    App().mainloop()
