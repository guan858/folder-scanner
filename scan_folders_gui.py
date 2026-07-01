#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
目录扫描 → XLSX / CSV（GUI 版）

依赖:
  - Python 3.6+ 标准库 (tkinter)
  - openpyxl （用于 .xlsx 导出）   pip install openpyxl

启动: python scan_folders_gui.py
"""

import csv
import os
import queue
import threading
import time
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# openpyxl 缺失时降级为「仅 CSV」
try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill
    from openpyxl.utils import get_column_letter
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False


# ---------- 默认配置 ----------

DEFAULT_EXCLUDES = [
    "node_modules",
    ".git",
    ".svn",
    ".hg",
    "$RECYCLE.BIN",
    "System Volume Information",
    "Recycled",
    ".Trashes",
    ".Spotlight-V100",
    ".fseventsd",
]


# ---------- 核心逻辑 ----------

def build_headers(max_depth):
    headers = []
    for i in range(1, max_depth + 1):
        cn = {1: "一级目录", 2: "二级目录", 3: "三级目录"}.get(i, f"{i}级目录")
        headers.append(cn)
    headers.append("完整路径")
    return headers


def parse_excludes(text):
    """从 Text widget 解析排除列表：每行一个，空行/注释(#)忽略。"""
    out = []
    for line in text.splitlines():
        name = line.strip()
        if not name or name.startswith("#"):
            continue
        out.append(name)
    return out


def scan_worker(root, output_xlsx, output_csv, log_q, stop_event, exclude_names):
    """后台线程：扫描 → 写 xlsx → 可选写 csv。"""
    if not os.path.isdir(root):
        log_q.put(("error", f"路径不存在或不是目录: {root}"))
        return

    abs_root = os.path.abspath(root)
    log_q.put(("info", f"开始扫描: {abs_root}"))
    if exclude_names:
        log_q.put(("info", f"排除规则（{len(exclude_names)} 项）: {', '.join(sorted(exclude_names))}"))
    else:
        log_q.put(("info", "排除规则: （无）"))

    # 大小写不敏感匹配：提前小写化
    exclude_lower = {n.lower() for n in exclude_names}
    rows = []
    sep = os.sep
    last_report_t = [0.0]
    stats = {"excluded": 0, "permission": 0}

    def walk(current, is_root=False):
        if stop_event.is_set():
            return
        base = os.path.basename(current) or current
        # 兜底：万一从别处调进来时命中排除列表（非 root）
        if not is_root and base.lower() in exclude_lower:
            log_q.put(("warn", f"[排除] {current}"))
            stats["excluded"] += 1
            return
        now = time.time()
        if now - last_report_t[0] > 0.3:
            log_q.put(("progress", current))
            last_report_t[0] = now
        try:
            entries = os.listdir(current)
        except (PermissionError, OSError, FileNotFoundError) as e:
            log_q.put(("warn", f"[跳过-权限] {current}: {e}"))
            stats["permission"] += 1
            return
        # 关键：在父级就过滤掉要排除的子目录，rows 里就不会有它们
        subdirs = []
        for name in entries:
            if stop_event.is_set():
                return
            full = os.path.join(current, name)
            try:
                is_dir = os.path.isdir(full)
            except OSError:
                continue
            if not is_dir:
                continue
            if name.lower() in exclude_lower:
                log_q.put(("warn", f"[排除] {full}"))
                stats["excluded"] += 1
                continue
            subdirs.append(name)
        subdirs.sort(key=lambda s: s.lower())
        for d in subdirs:
            p = os.path.join(current, d)
            rel = os.path.relpath(p, abs_root)
            parts = tuple(rel.split(sep))
            rows.append((parts, p))
            walk(p, is_root=False)

    walk(abs_root, is_root=True)

    if stop_event.is_set():
        log_q.put(("info", "已取消，未写入文件。"))
        return

    if not rows:
        log_q.put(("info", "未发现任何子目录（root 自身不计入）。"))

    max_depth = max((len(r[0]) for r in rows), default=1)
    headers = build_headers(max_depth)

    # 写 xlsx
    if output_xlsx:
        try:
            write_xlsx(output_xlsx, headers, rows, max_depth)
        except OSError as e:
            log_q.put(("error", f"写入 xlsx 失败: {e}"))
            return
        log_q.put(("info", f"xlsx 已写入: {output_xlsx}"))

    # 写 csv
    if output_csv:
        try:
            write_csv(output_csv, headers, rows, max_depth)
        except OSError as e:
            log_q.put(("error", f"写入 csv 失败: {e}"))
            return
        log_q.put(("info", f"csv 已写入:  {output_csv}"))

    log_q.put(("done", len(rows), max_depth, stats))


# ---------- 写入器 ----------

def write_csv(output, headers, rows, max_depth):
    with open(output, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(headers)
        for parts, full in rows:
            padded = list(parts) + [""] * (max_depth - len(parts))
            writer.writerow(padded + [full])


def write_xlsx(output, headers, rows, max_depth):
    wb = Workbook()
    ws = wb.active
    ws.title = "目录结构"

    # 表头样式
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center")

    for c_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=c_idx, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align

    # 数据
    for r_idx, (parts, full) in enumerate(rows, start=2):
        padded = list(parts) + [""] * (max_depth - len(parts))
        for c_idx, val in enumerate(padded + [full], start=1):
            ws.cell(row=r_idx, column=c_idx, value=val)

    # 冻结首行
    ws.freeze_panes = "A2"

    # 列宽自适应（限制最大 60，避免超长路径撑爆表格）
    for c_idx in range(1, len(headers) + 1):
        col_letter = get_column_letter(c_idx)
        max_len = len(str(ws.cell(row=1, column=c_idx).value or ""))
        for r_idx in range(2, ws.max_row + 1):
            v = ws.cell(row=r_idx, column=c_idx).value
            if v is not None:
                # 中文字符按 2 算宽度，更接近 Excel 显示效果
                w = sum(2 if ord(ch) > 127 else 1 for ch in str(v))
                if w > max_len:
                    max_len = w
        ws.column_dimensions[col_letter].width = min(max_len + 4, 60)

    # 行高
    ws.row_dimensions[1].height = 22

    wb.save(output)


# ---------- GUI ----------

class App:
    def __init__(self, root):
        self.root = root
        root.title("目录扫描 → XLSX/CSV")
        root.geometry("880x720")
        root.minsize(720, 600)

        self.log_q: "queue.Queue" = queue.Queue()
        self.worker = None
        self.stop_event = None

        self._build_ui()
        self.root.after(100, self._poll_queue)

    def _build_ui(self):
        pad = {"padx": 8, "pady": 5}

        # 标题栏（带 openpyxl 状态）
        title_frame = ttk.Frame(self.root)
        title_frame.pack(fill="x", **pad)
        ttk.Label(title_frame, text="目录扫描 → XLSX/CSV",
                  font=("Segoe UI", 14, "bold")).pack(side="left", padx=4)
        xlsx_state = "xlsx 输出: 已就绪 (openpyxl)" if HAS_OPENPYXL else "xlsx 输出: 不可用 (请 pip install openpyxl)"
        ttk.Label(title_frame, text=xlsx_state,
                  foreground=("green" if HAS_OPENPYXL else "red")).pack(side="right", padx=4)

        # 根目录
        frm_root = ttk.LabelFrame(self.root, text="根目录")
        frm_root.pack(fill="x", **pad)
        self.var_root = tk.StringVar()
        ttk.Entry(frm_root, textvariable=self.var_root).pack(
            side="left", fill="x", expand=True, padx=6, pady=6
        )
        ttk.Button(frm_root, text="浏览…", command=self._browse_root).pack(
            side="left", padx=6, pady=6
        )

        # 输出 + 格式
        frm_out = ttk.LabelFrame(self.root, text="输出")
        frm_out.pack(fill="x", **pad)
        self.var_out = tk.StringVar()
        ttk.Entry(frm_out, textvariable=self.var_out).pack(
            side="left", fill="x", expand=True, padx=6, pady=6
        )
        ttk.Button(frm_out, text="另存为…", command=self._save_as).pack(
            side="left", padx=6, pady=6
        )
        self.var_also_csv = tk.BooleanVar(value=False)
        ttk.Checkbutton(frm_out, text="同时输出 CSV",
                        variable=self.var_also_csv,
                        command=self._on_format_change).pack(side="left", padx=6)

        # 排除规则
        frm_ex = ttk.LabelFrame(self.root, text="排除规则（按目录名匹配，大小写不敏感；整行 # 开头视为注释）")
        frm_ex.pack(fill="x", **pad)
        ex_inner = ttk.Frame(frm_ex)
        ex_inner.pack(fill="both", expand=True, padx=6, pady=6)
        self.txt_exclude = tk.Text(ex_inner, height=6, font=("Consolas", 10), wrap="none")
        self.txt_exclude.pack(side="left", fill="both", expand=True)
        sb_ex = ttk.Scrollbar(ex_inner, orient="vertical", command=self.txt_exclude.yview)
        sb_ex.pack(side="right", fill="y")
        self.txt_exclude.configure(yscrollcommand=sb_ex.set)
        self.txt_exclude.insert("1.0", "\n".join(DEFAULT_EXCLUDES))

        ex_btn = ttk.Frame(frm_ex)
        ex_btn.pack(fill="x", padx=6, pady=(0, 6))
        ttk.Button(ex_btn, text="恢复默认", command=self._reset_excludes).pack(side="left")
        ttk.Button(ex_btn, text="清空", command=lambda: self.txt_exclude.delete("1.0", "end")).pack(side="left", padx=4)

        # 进度
        frm_prog = ttk.Frame(self.root)
        frm_prog.pack(fill="x", **pad)
        self.progress = ttk.Progressbar(frm_prog, mode="indeterminate")
        self.progress.pack(side="left", fill="x", expand=True, padx=6)
        self.lbl_status = ttk.Label(frm_prog, text="就绪", anchor="w", width=44)
        self.lbl_status.pack(side="left", padx=6)

        # 日志
        frm_log = ttk.LabelFrame(self.root, text="日志")
        frm_log.pack(fill="both", expand=True, **pad)
        self.txt_log = tk.Text(frm_log, wrap="none", height=10, font=("Consolas", 9))
        self.txt_log.pack(side="left", fill="both", expand=True, padx=6, pady=6)
        sb = ttk.Scrollbar(frm_log, orient="vertical", command=self.txt_log.yview)
        sb.pack(side="right", fill="y", pady=6)
        self.txt_log.configure(yscrollcommand=sb.set)

        # 底部按钮
        frm_btn = ttk.Frame(self.root)
        frm_btn.pack(fill="x", **pad)
        self.btn_start = ttk.Button(frm_btn, text="开始扫描", command=self._on_start)
        self.btn_start.pack(side="left", padx=6)
        self.btn_cancel = ttk.Button(frm_btn, text="取消", command=self._on_cancel, state="disabled")
        self.btn_cancel.pack(side="left", padx=6)
        ttk.Button(frm_btn, text="清空日志", command=self._clear_log).pack(side="left", padx=6)
        ttk.Button(frm_btn, text="退出", command=self.root.destroy).pack(side="right", padx=6)

    # ---- 动作 ----

    def _browse_root(self):
        d = filedialog.askdirectory(title="选择要扫描的根目录")
        if not d:
            return
        self.var_root.set(d)
        if not self.var_out.get().strip():
            self.var_out.set(self._default_output(d))

    def _save_as(self):
        if not HAS_OPENPYXL and not self.var_also_csv.get():
            default_ext = ".csv"
            filetypes = [("CSV 文件", "*.csv"), ("所有文件", "*.*")]
        else:
            default_ext = ".xlsx"
            filetypes = [("Excel 文件", "*.xlsx"), ("CSV 文件", "*.csv"), ("所有文件", "*.*")]
        f = filedialog.asksaveasfilename(
            title="选择输出文件位置",
            defaultextension=default_ext,
            filetypes=filetypes,
            initialfile="folder_list.xlsx",
        )
        if f:
            self.var_out.set(f)

    def _on_format_change(self):
        # 切换格式时，自动修正输出文件扩展名（如果用户没改过）
        cur = self.var_out.get().strip()
        if not cur:
            return
        stem, ext = os.path.splitext(cur)
        if self.var_also_csv.get() and ext.lower() == ".xlsx":
            pass  # 主输出保持 xlsx
        # 如果当前是 .xlsx 但 openpyxl 不可用 → 提示
        if ext.lower() == ".xlsx" and not HAS_OPENPYXL:
            messagebox.showwarning("提示", "未安装 openpyxl，无法输出 xlsx。\n请先 pip install openpyxl，或勾选「同时输出 CSV」。")

    def _reset_excludes(self):
        self.txt_exclude.delete("1.0", "end")
        self.txt_exclude.insert("1.0", "\n".join(DEFAULT_EXCLUDES))

    def _default_output(self, root_path):
        abs_root = os.path.abspath(root_path)
        base = os.path.basename(abs_root) or "root"
        drive, _ = os.path.splitdrive(abs_root)
        if drive and not base:
            base = drive.replace(":", "").strip() or "root"
        ext = ".xlsx" if HAS_OPENPYXL else ".csv"
        return os.path.join(abs_root, f"folder_list_{base}{ext}")

    def _on_start(self):
        root_path = self.var_root.get().strip().strip('"').strip("'")
        out_path = self.var_out.get().strip().strip('"').strip("'")
        if not root_path:
            messagebox.showwarning("提示", "请先选择根目录。")
            return
        if not out_path:
            out_path = self._default_output(root_path)
            self.var_out.set(out_path)
        if not os.path.isdir(root_path):
            messagebox.showerror("错误", f"路径不存在或不是目录:\n{root_path}")
            return

        ext = os.path.splitext(out_path)[1].lower()
        want_xlsx = ext == ".xlsx"
        want_csv = ext == ".csv" or self.var_also_csv.get()
        if want_xlsx and not HAS_OPENPYXL:
            messagebox.showerror("错误", "未安装 openpyxl，无法输出 xlsx。\n请先 pip install openpyxl。")
            return

        exclude_names = parse_excludes(self.txt_exclude.get("1.0", "end"))

        # 派生 csv 路径（如果需要）
        output_csv = None
        if want_csv:
            if ext == ".csv":
                output_csv = out_path
            else:
                stem = os.path.splitext(out_path)[0]
                output_csv = stem + ".csv"

        self._clear_log()
        self._append_log(f"输出 xlsx: {out_path if want_xlsx else '（未选）'}")
        if output_csv:
            self._append_log(f"输出 csv:  {output_csv}")
        self._append_log(f"排除规则（{len(exclude_names)} 项）: {', '.join(exclude_names) if exclude_names else '（无）'}")

        self.btn_start.configure(state="disabled")
        self.btn_cancel.configure(state="normal")
        self.progress.configure(mode="indeterminate")
        self.progress.start(12)
        self.lbl_status.configure(text="扫描中…")
        self.stop_event = threading.Event()

        self.worker = threading.Thread(
            target=scan_worker,
            args=(root_path, out_path if want_xlsx else None, output_csv,
                  self.log_q, self.stop_event, exclude_names),
            daemon=True,
        )
        self.worker.start()

    def _on_cancel(self):
        if self.stop_event is not None:
            self.stop_event.set()
            self.lbl_status.configure(text="正在取消…")
            self.btn_cancel.configure(state="disabled")

    def _clear_log(self):
        self.txt_log.delete("1.0", "end")

    def _append_log(self, line):
        self.txt_log.insert("end", line + "\n")
        self.txt_log.see("end")

    def _set_status(self, text):
        self.lbl_status.configure(text=text)

    def _finish(self, success=True):
        self.progress.stop()
        self.progress.configure(mode="determinate", value=100 if success else 0)
        self.btn_start.configure(state="normal")
        self.btn_cancel.configure(state="disabled")
        self.worker = None
        self.stop_event = None

    def _poll_queue(self):
        try:
            while True:
                msg = self.log_q.get_nowait()
                kind = msg[0]
                if kind in ("info", "warn"):
                    self._append_log(msg[1])
                elif kind == "error":
                    self._append_log("[错误] " + msg[1])
                    self._finish(success=False)
                    self._set_status("出错")
                    messagebox.showerror("错误", msg[1])
                elif kind == "progress":
                    p = msg[1]
                    if len(p) > 60:
                        p = "…" + p[-59:]
                    self._set_status(p)
                elif kind == "done":
                    _, count, depth, stats = msg
                    self._append_log(
                        f"完成! 共 {count} 个目录，最深 {depth} 层，"
                        f"排除 {stats['excluded']} 个、权限跳过 {stats['permission']} 个"
                    )
                    self._finish(success=True)
                    self._set_status(f"完成 · {count} 个目录")
                    messagebox.showinfo(
                        "完成",
                        f"扫描完成！\n\n共 {count} 个目录\n最深 {depth} 层\n"
                        f"排除 {stats['excluded']} 个、权限跳过 {stats['permission']} 个",
                    )
        except queue.Empty:
            pass
        self.root.after(100, self._poll_queue)


def main():
    root = tk.Tk()
    try:
        style = ttk.Style()
        if "vista" in style.theme_names():
            style.theme_use("vista")
        elif "clam" in style.theme_names():
            style.theme_use("clam")
    except Exception:
        pass
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()