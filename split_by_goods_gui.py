#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
物流预报 Excel 拆分工具
按客户单号中的 box_no + goods_type_name 分组拆分
"""

import sys
import os
import re
import threading
from collections import OrderedDict

# Windows PyInstaller 打包时隐藏控制台窗口
if sys.platform == "win32":
    import ctypes
    try:
        ctypes.windll.kernel32.SetConsoleTitleW("物流预报拆分工具")
    except Exception:
        pass

try:
    import openpyxl
except ImportError:
    import subprocess
    subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl", "-q"])
    import openpyxl

import tkinter as tk
from tkinter import filedialog, ttk


# ── 颜色 & 字体 ──────────────────────────────────────────────
BG       = "#F5F6FA"
CARD     = "#FFFFFF"
PRIMARY  = "#4F6EF7"
PRIMARY_H= "#3A56D4"
SUCCESS  = "#22C55E"
DANGER   = "#EF4444"
TEXT     = "#1E1E2E"
SUBTEXT  = "#6B7280"
BORDER   = "#E5E7EB"
FONT     = ("Segoe UI", 10)
FONT_B   = ("Segoe UI", 10, "bold")
FONT_H   = ("Segoe UI", 14, "bold")
FONT_SM  = ("Segoe UI", 9)


# ── 核心逻辑 ─────────────────────────────────────────────────
def parse_group_key(order_sn: str):
    parts = order_sn.strip().split('-')
    if len(parts) < 4:
        return None
    return f"{parts[-3]}-{parts[-2]}"


def split_excel(input_path: str, log_cb, done_cb):
    try:
        wb = openpyxl.load_workbook(input_path)
        ws = wb.active
        header = [cell.value for cell in ws[1]]

        groups = OrderedDict()
        skipped = 0

        for row in ws.iter_rows(min_row=2, values_only=True):
            order_sn = row[0]
            if not order_sn:
                skipped += 1
                continue
            key = parse_group_key(str(order_sn))
            if key is None:
                log_cb(f"⚠ 无法解析: {order_sn}", "warn")
                skipped += 1
                continue
            groups.setdefault(key, []).append(row)

        if not groups:
            log_cb("❌ 未找到有效数据，请检查文件格式", "error")
            done_cb(False)
            return

        base_name = os.path.splitext(os.path.basename(input_path))[0]
        output_dir = os.path.join(os.path.dirname(os.path.abspath(input_path)),
                                  f"{base_name}_split")
        os.makedirs(output_dir, exist_ok=True)

        log_cb(f"识别到 {len(groups)} 个分组，开始拆分...", "info")
        total = 0

        for key, rows in groups.items():
            new_wb = openpyxl.Workbook()
            new_ws = new_wb.active
            new_ws.title = "Sheet1"
            new_ws.append(header)
            for row in rows:
                new_ws.append(list(row))
            safe_key = re.sub(r'[\\/:*?"<>|]', '_', key)
            out_path = os.path.join(output_dir, f"{safe_key}.xlsx")
            new_wb.save(out_path)
            total += len(rows)
            log_cb(f"✓  {safe_key}.xlsx  ({len(rows)} 行)", "ok")

        log_cb("─" * 42, "sep")
        log_cb(f"完成！共 {total} 行 → {len(groups)} 个文件", "success")
        log_cb(f"📁 {output_dir}", "path")
        done_cb(True, output_dir)

    except Exception as e:
        log_cb(f"❌ 错误: {e}", "error")
        done_cb(False)


# ── GUI ──────────────────────────────────────────────────────
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("物流预报拆分工具")
        self.resizable(False, False)
        self.configure(bg=BG)
        self._center(520, 540)
        self._build()

    def _center(self, w, h):
        self.update_idletasks()
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        self.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")

    def _build(self):
        # ── 顶部标题 ──
        top = tk.Frame(self, bg=PRIMARY, height=56)
        top.pack(fill="x")
        tk.Label(top, text="📦  物流预报 Excel 拆分工具",
                 bg=PRIMARY, fg="white", font=("Segoe UI", 13, "bold"),
                 pady=14).pack(side="left", padx=20)

        # ── 主体卡片 ──
        card = tk.Frame(self, bg=CARD, bd=0, relief="flat",
                        highlightbackground=BORDER, highlightthickness=1)
        card.pack(fill="both", expand=True, padx=18, pady=14)

        # 文件选择区
        tk.Label(card, text="选择 Excel 文件", font=FONT_B,
                 bg=CARD, fg=TEXT).pack(anchor="w", padx=20, pady=(18, 6))

        row = tk.Frame(card, bg=CARD)
        row.pack(fill="x", padx=20)

        self.path_var = tk.StringVar(value="")
        entry = tk.Entry(row, textvariable=self.path_var, font=FONT,
                         bg="#F9FAFB", fg=TEXT, relief="flat",
                         highlightbackground=BORDER, highlightthickness=1,
                         state="readonly", readonlybackground="#F9FAFB")
        entry.pack(side="left", fill="x", expand=True, ipady=7, padx=(0, 8))

        self._btn_browse = self._make_btn(row, "浏览", self._browse,
                                          bg=PRIMARY, fg="white", width=7)
        self._btn_browse.pack(side="left")

        # 说明文字
        tk.Label(card, text="支持格式：.xlsx  |  按客户单号中 box_no + goods_type_name 分组",
                 font=FONT_SM, bg=CARD, fg=SUBTEXT).pack(anchor="w", padx=20, pady=(6, 0))

        # 分割线
        ttk.Separator(card, orient="horizontal").pack(fill="x", padx=20, pady=14)

        # 开始按钮
        self._btn_run = self._make_btn(card, "开始拆分", self._run,
                                       bg=PRIMARY, fg="white",
                                       font=("Segoe UI", 11, "bold"),
                                       state="disabled")
        self._btn_run.pack(padx=20, fill="x", ipady=10)

        # 日志区
        tk.Label(card, text="运行日志", font=FONT_B,
                 bg=CARD, fg=TEXT).pack(anchor="w", padx=20, pady=(14, 4))

        log_frame = tk.Frame(card, bg=CARD)
        log_frame.pack(fill="both", expand=True, padx=20, pady=(0, 16))

        self.log_box = tk.Text(log_frame, font=("Consolas", 9),
                               bg="#F9FAFB", fg=TEXT, relief="flat",
                               highlightbackground=BORDER, highlightthickness=1,
                               state="disabled", wrap="word", height=12)
        sb = ttk.Scrollbar(log_frame, command=self.log_box.yview)
        self.log_box.configure(yscrollcommand=sb.set)
        self.log_box.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        # 颜色 tag
        self.log_box.tag_config("ok",      foreground=SUCCESS)
        self.log_box.tag_config("success", foreground=SUCCESS, font=("Consolas", 9, "bold"))
        self.log_box.tag_config("error",   foreground=DANGER)
        self.log_box.tag_config("warn",    foreground="#F59E0B")
        self.log_box.tag_config("info",    foreground=PRIMARY)
        self.log_box.tag_config("path",    foreground=SUBTEXT)
        self.log_box.tag_config("sep",     foreground=BORDER)

    # ── 工具方法 ──
    def _make_btn(self, parent, text, cmd, bg=PRIMARY, fg="white",
                  font=FONT_B, width=None, state="normal", **kw):
        btn = tk.Button(parent, text=text, command=cmd,
                        bg=bg, fg=fg, font=font,
                        relief="flat", cursor="hand2",
                        activebackground=PRIMARY_H, activeforeground="white",
                        state=state, bd=0, padx=12, pady=0,
                        width=width, **kw)
        btn.bind("<Enter>", lambda e: btn.config(bg=PRIMARY_H) if btn["state"] == "normal" else None)
        btn.bind("<Leave>", lambda e: btn.config(bg=bg) if btn["state"] == "normal" else None)
        return btn

    def _browse(self):
        path = filedialog.askopenfilename(
            title="选择物流预报 Excel",
            filetypes=[("Excel 文件", "*.xlsx *.xls"), ("所有文件", "*.*")]
        )
        if path:
            self.path_var.set(path)
            self._btn_run.config(state="normal")
            self._log_clear()
            self._log(f"已选择: {os.path.basename(path)}", "info")

    def _run(self):
        path = self.path_var.get()
        if not path or not os.path.exists(path):
            self._log("❌ 请先选择有效的 Excel 文件", "error")
            return
        self._btn_run.config(state="disabled", text="处理中...")
        self._btn_browse.config(state="disabled")
        self._log_clear()
        self._log(f"开始处理: {os.path.basename(path)}", "info")
        threading.Thread(target=split_excel,
                         args=(path, self._log, self._on_done),
                         daemon=True).start()

    def _on_done(self, success, output_dir=None):
        self.after(0, lambda: self._btn_run.config(
            state="normal", text="开始拆分",
            bg=SUCCESS if success else DANGER))
        self.after(0, lambda: self._btn_browse.config(state="normal"))
        # 2秒后恢复按钮颜色
        self.after(2000, lambda: self._btn_run.config(bg=PRIMARY))

    def _log(self, msg, tag=""):
        def _write():
            self.log_box.config(state="normal")
            self.log_box.insert("end", msg + "\n", tag)
            self.log_box.see("end")
            self.log_box.config(state="disabled")
        self.after(0, _write)

    def _log_clear(self):
        self.log_box.config(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.config(state="disabled")


if __name__ == "__main__":
    app = App()
    app.mainloop()
