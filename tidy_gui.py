"""Desktop interface for the Folder Tidy Tool."""

import os
import re
import subprocess
import sys
import threading
import tkinter as tk
from collections import Counter
from pathlib import Path
from queue import Empty, SimpleQueue
from tkinter import filedialog, font, messagebox, scrolledtext, ttk


EXCEL_TYPES = [("Excel 工作簿", "*.xlsx *.xlsm")]
STATUS_LABELS = {
    "ready": "待执行",
    "unmatched": "未匹配",
    "conflict": "冲突",
    "skipped": "跳过",
    "invalid": "无效",
    "succeeded": "已完成",
    "failed": "失败",
}
PAGE_SIZE = 200
SURFACE = "#ffffff"
WINDOW = "#f1f5f9"
TEXT = "#1e293b"
MUTED = "#475569"
BORDER = "#dbe4ee"
ACCENT = "#1d4ed8"
ACCENT_HOVER = "#1e40af"


def _local_path(path):
    return os.path.abspath(os.path.expanduser(path))


def _validate_excel(path, optional=False):
    if optional and not path:
        return None
    path = _local_path(path)
    if Path(path).suffix.lower() not in (".xlsx", ".xlsm") or not os.path.isfile(path):
        raise ValueError("请选择现有的 .xlsx 或 .xlsm 工作簿。")
    return _local_path(path)


def _validate_folder(path):
    if not path or not os.path.isdir(_local_path(path)):
        raise ValueError("请选择现有的源文件夹。")
    return _local_path(path)


def _open_path(path):
    if sys.platform == "win32":
        if Path(path).suffix.lower() == ".jsonl":
            notepad = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32" / "notepad.exe"
            subprocess.Popen([notepad, os.fspath(path)])
        else:
            os.startfile(path)
    else:
        opener = "open" if sys.platform == "darwin" else "xdg-open"
        subprocess.Popen([opener, os.fspath(path)], start_new_session=True)


def _enable_drop(root):
    try:
        from tkinterdnd2 import DND_FILES, TkinterDnD

        require = getattr(TkinterDnD, "require", None) or getattr(TkinterDnD, "_require", None)
        if require is None:
            return None
        require(root)
        return DND_FILES
    except (ImportError, RuntimeError, tk.TclError):
        return None


def _configure_theme(root, bold_font):
    style = ttk.Style(root)
    style.theme_use("clam")
    style.configure(".", background=SURFACE, foreground=TEXT, bordercolor=BORDER, lightcolor=SURFACE,
                    darkcolor=SURFACE, focuscolor=ACCENT)
    style.configure("Shell.TFrame", background=WINDOW)
    style.configure("Shell.TLabel", background=WINDOW)
    style.configure("Footnote.Shell.TLabel", foreground=MUTED)
    style.configure("TNotebook", background=WINDOW, padding=0)
    style.configure("TNotebook.Tab", background=WINDOW, foreground=MUTED, padding=(14, 7))
    style.map("TNotebook.Tab", background=[("selected", SURFACE), ("active", "#e7effb")],
              foreground=[("selected", TEXT)], padding=[("selected", (14, 7))],
              lightcolor=[("selected", SURFACE), ("!selected", WINDOW)])
    style.configure("TButton", padding=(8, 4))
    style.map("TButton", background=[("active", "#e7effb")])
    style.configure("Action.TButton", padding=(13, 6), font=bold_font)
    style.configure("Primary.Action.TButton", background=ACCENT, foreground=SURFACE,
                    bordercolor=ACCENT, lightcolor=ACCENT, darkcolor=ACCENT)
    style.map("Primary.Action.TButton", background=[("disabled", WINDOW), ("active", ACCENT_HOVER)],
              foreground=[("disabled", MUTED)], bordercolor=[("disabled", BORDER)],
              lightcolor=[("disabled", WINDOW)], darkcolor=[("disabled", WINDOW)])
    style.map("TCombobox", fieldbackground=[("readonly", SURFACE)])
    style.configure("Horizontal.TProgressbar", background=ACCENT, troughcolor=WINDOW)
    style.configure("Preview.Treeview", rowheight=max(27, bold_font.metrics("linespace") + 8),
                    fieldbackground=SURFACE, foreground=TEXT)
    style.configure("Preview.Treeview.Heading", background=WINDOW, foreground=TEXT,
                    font=bold_font, padding=(6, 5))
    style.map("Preview.Treeview", background=[("selected", "#dbeafe")], foreground=[("selected", TEXT)])


class FolderTidyApp:
    def __init__(self, root, backend):
        self.root = root
        self.backend = backend
        config = backend.load_config()
        self.cfg = config if isinstance(config, dict) else {}
        self.drop_type = _enable_drop(root)
        self.events = SimpleQueue()
        self.job = None

        version = getattr(backend, "APP_VERSION", "")
        root.title(f"{backend.APP_NAME} · v{version}" if version else backend.APP_NAME)
        root.geometry("1040x760")
        root.minsize(720, 570)
        root.protocol("WM_DELETE_WINDOW", self.close)
        icon = None
        try:
            icon = tk.PhotoImage(master=root, file=backend._resource_path(os.path.join("assets", "icon.png")))
        except tk.TclError:
            pass
        try:
            root.iconbitmap(default=backend._resource_path(os.path.join("assets", "icon.ico")))
        except tk.TclError:
            if icon is not None:
                root.iconphoto(True, icon)

        self.title_font = font.nametofont("TkDefaultFont", root=root).copy()
        self.title_font.configure(size=18, weight="bold")
        self.bold_font = font.nametofont("TkDefaultFont", root=root).copy()
        self.bold_font.configure(weight="bold")
        _configure_theme(root, self.bold_font)

        shell = ttk.Frame(root, padding=(16, 12), style="Shell.TFrame")
        shell.pack(fill="both", expand=True)
        header = ttk.Frame(shell, style="Shell.TFrame")
        header.pack(fill="x", pady=(0, 10))
        if icon is not None:
            factor = max(1, icon.width() // 34)
            self.header_icon = icon.subsample(factor)
            ttk.Label(header, image=self.header_icon, style="Shell.TLabel").pack(side="left", padx=(0, 8))
        ttk.Label(header, text=backend.APP_NAME, font=self.title_font, style="Shell.TLabel").pack(side="left")
        tabs = ttk.Notebook(shell)
        tabs.pack(fill="both", expand=True)
        self.pages = (
            OperationPage(self, tabs, "classify"),
            ScanPage(self, tabs),
            OperationPage(self, tabs, "rename"),
            OperationPage(self, tabs, "group"),
        )
        for page in self.pages:
            tabs.add(page, text=page.title)
        self.status = tk.StringVar(root)
        self.set_idle_status()
        ttk.Label(shell, textvariable=self.status, style="Footnote.Shell.TLabel").pack(fill="x", pady=(8, 0))
        root.after(40, self.poll_events)

    @property
    def busy(self):
        return self.job is not None

    def set_idle_status(self):
        self.status.set("可拖入 Excel 或文件夹，也可点击浏览。" if self.drop_type else "可点击浏览选择 Excel 或文件夹。")

    def close(self):
        if self.busy:
            messagebox.showinfo("任务正在运行", "请等待当前任务完成后再关闭窗口。", parent=self.root)
            return
        self.root.destroy()

    def run_job(self, page, label, work, completed, *, writes=False):
        if self.busy:
            return
        self.job = (page, completed)
        if writes:
            for other in self.pages:
                if other is not page and isinstance(other, OperationPage) and other.plan is not None:
                    other.invalidate_plan("文件系统可能已改变，请重新预览。")
        for other in self.pages:
            other.refresh_controls()
        self.status.set(f"{page.title}：{label}")
        page.begin_job(label)

        def worker():
            def log(message):
                self.events.put(("log", str(message)))

            def progress(done, total):
                self.events.put(("progress", (done, total)))

            try:
                value = work(log, progress)
            except Exception as exc:
                self.events.put(("error", exc))
            else:
                self.events.put(("done", value))

        threading.Thread(target=worker, daemon=True).start()

    def poll_events(self):
        messages = []
        progress = None
        for _ in range(250):
            try:
                kind, value = self.events.get_nowait()
            except Empty:
                break
            page, completed = self.job
            if kind == "log":
                messages.append(value)
            elif kind == "progress":
                progress = value
            else:
                if messages:
                    page.append_log(messages)
                    messages.clear()
                self.job = None
                page.finish_job()
                self.set_idle_status()
                if kind == "error":
                    page.show_error(value)
                else:
                    completed(value)
                for other in self.pages:
                    other.refresh_controls()
                break
        if messages:
            page.append_log(messages)
        if progress and self.busy:
            page.set_progress(*progress)
        self.root.after(40, self.poll_events)


class ToolPage(ttk.Frame):
    def __init__(self, app, parent):
        super().__init__(parent, padding=(12, 11))
        self.app = app
        self.fields = {}
        self.editors = []
        self.result_files = {}
        self.columnconfigure(0, weight=1)

    def variable(self, key, default=""):
        var = tk.StringVar(self, value=self.app.cfg.get(key, default))
        self.fields[key] = var
        return var

    def remember(self):
        self.app.cfg.update({key: var.get().strip() for key, var in self.fields.items()})
        self.app.backend.save_config(self.app.cfg)

    def path_field(self, parent, row, label, kind, key=None, optional=False):
        frame = ttk.Frame(parent)
        frame.grid(row=row, column=0, sticky="ew", pady=3)
        frame.columnconfigure(1, weight=1)
        var = self.variable(key) if key else tk.StringVar(self)
        ttk.Label(frame, text=label, width=20).grid(row=0, column=0, sticky="w")
        entry = ttk.Entry(frame, textvariable=var, width=20)
        entry.grid(row=0, column=1, sticky="ew", padx=(0, 6))

        def browse():
            current = Path(os.path.expanduser(var.get().strip()))
            proposed = current if current.is_dir() else current.parent
            options = {"parent": self.app.root, "title": label}
            if var.get() and proposed.is_dir():
                options["initialdir"] = proposed
            if kind == "folder":
                path = filedialog.askdirectory(**options, mustexist=not optional)
            elif kind == "save":
                path = filedialog.asksaveasfilename(
                    **options, defaultextension=".xlsx", filetypes=[("Excel 工作簿", "*.xlsx")],
                    initialfile=current.name if var.get() else "目录清单.xlsx", confirmoverwrite=False,
                )
            else:
                path = filedialog.askopenfilename(**options, filetypes=EXCEL_TYPES)
            if path:
                var.set(path)

        button = ttk.Button(frame, text="另存为…" if kind == "save" else "浏览…", command=browse)
        button.grid(row=0, column=2, sticky="e")
        self.editors.extend((entry, button))
        if self.app.drop_type and kind != "save":
            def drop(event):
                if not self.app.busy and "disabled" not in entry.state():
                    try:
                        paths = entry.tk.splitlist(event.data)
                    except tk.TclError:
                        return "refuse_drop"
                    if paths:
                        var.set(paths[0])
                return "copy"

            entry.drop_target_register(self.app.drop_type)
            entry.dnd_bind("<<Drop>>", drop)
        return var, frame

    def add_choices(self, parent, row, label, var, choices):
        frame = ttk.Frame(parent)
        frame.grid(row=row, column=0, sticky="ew", pady=3)
        ttk.Label(frame, text=label, width=20).pack(side="left")
        for text, value in choices:
            radio = ttk.Radiobutton(frame, text=text, variable=var, value=value)
            radio.pack(side="left", padx=(0, 16))
            self.editors.append(radio)

    def status_widgets(self, row):
        panel = ttk.Frame(self)
        panel.grid(row=row, column=0, sticky="ew", pady=(8, 0))
        panel.columnconfigure(0, weight=1)
        self.message = tk.StringVar(self)
        summary = ttk.Label(panel, textvariable=self.message, font=self.app.bold_font, justify="left")
        summary.grid(row=0, column=0, columnspan=2, sticky="ew")
        panel.bind("<Configure>", lambda event: summary.configure(wraplength=max(220, event.width - 10)))
        self.progress = ttk.Progressbar(panel, mode="determinate")
        self.progress.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(4, 2))
        self.progress.grid_remove()

        self.result_bar = ttk.Frame(panel)
        self.result_bar.grid(row=2, column=0, sticky="w", pady=(3, 0))
        self.result_bar.grid_remove()
        ttk.Checkbutton(panel, text="查看运行日志", command=self.toggle_log,
                        variable=self.show_log).grid(row=2, column=1, sticky="e")

    def log_widget(self, row):
        self.show_log = tk.BooleanVar(self)
        self.log = scrolledtext.ScrolledText(self, height=4, wrap="word", state="disabled")
        self.log.grid(row=row, column=0, sticky="ew", pady=(5, 0))
        self.log.grid_remove()

    def toggle_log(self):
        if self.show_log.get():
            self.log.grid()
        else:
            self.log.grid_remove()

    def append_log(self, messages):
        self.log.configure(state="normal")
        self.log.insert("end", "\n".join(messages) + "\n")
        line_count = int(self.log.index("end-1c").split(".")[0])
        if line_count > 3000:
            self.log.delete("1.0", f"{line_count - 3000 + 1}.0")
        self.log.see("end")
        self.log.configure(state="disabled")

    def begin_job(self, label):
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")
        self.message.set(label)
        self.progress.configure(mode="indeterminate", value=0)
        self.progress.grid()
        self.progress.start(14)

    def set_progress(self, done, total):
        if str(self.progress.cget("mode")) == "indeterminate":
            self.progress.stop()
        self.progress.configure(mode="determinate", maximum=max(total, 1), value=done)
        self.message.set(f"正在处理 {done} / {total} 项…")

    def finish_job(self):
        self.progress.stop()
        self.progress.grid_remove()

    def show_error(self, error):
        self.append_log([str(error)])
        self.message.set(f"任务失败：{error}")

    def clear_result(self):
        self.result_files.clear()
        for child in self.result_bar.winfo_children():
            child.destroy()
        self.result_bar.grid_remove()

    def show_results(self, output_dir, report_path=None, journal_path=None):
        self.clear_result()
        for label, path in (
            ("打开报告", report_path),
            ("打开输出目录", output_dir),
            ("打开操作记录", journal_path),
        ):
            if path and os.path.exists(path):
                self.result_files[label] = path
                ttk.Button(self.result_bar, text=label,
                           command=lambda file=path: self.open_result(file)).pack(side="left", padx=(0, 5))
        if self.result_files:
            self.result_bar.grid()

    def open_result(self, path):
        try:
            if not os.path.exists(path):
                raise FileNotFoundError(path)
            _open_path(path)
        except OSError as exc:
            messagebox.showerror("无法打开", str(exc), parent=self.app.root)

    def refresh_controls(self):
        for widget in self.editors:
            widget.state(("disabled",) if self.app.busy else ("!disabled",))


class OperationPage(ToolPage):
    def __init__(self, app, parent, kind):
        super().__init__(app, parent)
        self.kind = kind
        self.title = {
            "classify": "Excel 分类",
            "rename": "批量重命名",
            "group": "同名归组",
        }[kind]
        self.plan = None
        self.result_plan = None
        self.outcomes = {}
        self.ready_count = 0
        self.page_index = 0
        self.visible_items = ()
        self.row_items = {}

        form = ttk.Frame(self)
        form.grid(row=0, column=0, sticky="ew")
        form.columnconfigure(0, weight=1)
        if kind == "group":
            self.make_group_form(form)
        else:
            self.make_excel_form(form)

        actions = ttk.Frame(self)
        actions.grid(row=1, column=0, sticky="ew", pady=(9, 5))
        self.preview_button = ttk.Button(actions, text="预览结果", style="Action.TButton", command=self.preview)
        self.preview_button.pack(side="left", padx=(0, 6))
        self.execute_button = ttk.Button(actions, text="执行", style="Action.TButton", command=self.execute)
        self.execute_button.pack(side="left")

        filters = ttk.Frame(self)
        filters.grid(row=2, column=0, sticky="ew", pady=(2, 4))
        ttk.Label(filters, text="处理明细", font=self.app.bold_font).pack(side="left")
        ttk.Label(filters, text="筛选").pack(side="left", padx=(14, 4))
        self.filter = ttk.Combobox(filters, width=9, state="readonly",
                                   values=("全部", *STATUS_LABELS.values()))
        self.filter.current(0)
        self.filter.pack(side="left")
        self.filter.bind("<<ComboboxSelected>>", self.apply_filter)
        self.page_next = ttk.Button(filters, text="下一页", width=6, command=lambda: self.change_page(1))
        self.page_next.pack(side="right")
        self.page_label = ttk.Label(filters, width=9, anchor="center")
        self.page_label.pack(side="right")
        self.page_prev = ttk.Button(filters, text="上一页", width=6, command=lambda: self.change_page(-1))
        self.page_prev.pack(side="right")

        self.make_preview_table()
        self.details = tk.StringVar(self)
        detail_box = ttk.Label(self, textvariable=self.details, justify="left")
        detail_box.grid(row=4, column=0, sticky="ew", pady=(5, 0))
        self.bind("<Configure>", lambda event: detail_box.configure(wraplength=max(220, event.width - 28)))
        self.log_widget(6)
        self.status_widgets(5)

        for var in self.fields.values():
            var.trace_add("write", self.inputs_changed)
        self.refresh_controls()
        self.invalidate_plan()

    def make_excel_form(self, form):
        self.excel, _ = self.path_field(form, 0, "分类 Excel" if self.kind == "classify" else "重命名 Excel",
                                        "excel", f"{self.kind}_excel")
        self.source, _ = self.path_field(form, 1, "源文件夹", "folder", f"{self.kind}_dir")
        self.mode = self.variable(f"{self.kind}_obj", "dirs")
        if self.mode.get() not in ("dirs", "files", "both"):
            self.mode.set("dirs")
        self.add_choices(form, 2, "处理对象", self.mode,
                         (("文件夹", "dirs"), ("文件", "files"), ("全部", "both")))

        self.action = self.variable(f"{self.kind}_action", "move")
        if self.action.get() not in ("move", "copy"):
            self.action.set("move")
        move_label = "移动" if self.kind == "classify" else "原位重命名"
        self.add_choices(form, 3, "处理方式", self.action, ((move_label, "move"), ("复制到新目录", "copy")))
        self.output, self.output_field = self.path_field(
            form, 4, "输出目录", "folder", f"{self.kind}_outdir", optional=True,
        )

    def make_group_form(self, form):
        self.source, _ = self.path_field(form, 0, "源文件夹", "folder", "group_dir")
        self.mode = self.variable("group_mode", "full")
        if self.mode.get() not in ("full", "prefix"):
            self.mode.set("full")
        self.add_choices(form, 1, "归组方式", self.mode,
                         (("按文件名（去除扩展名）", "full"), ("按文件名前 N 位", "prefix")))
        self.prefix = self.variable("group_prefix", "5")
        self.exts = self.variable("group_exts")
        self.prefix_field = self.text_field(form, 2, "前缀字符数", self.prefix, width=7)
        self.text_field(form, 3, "扩展名（可选）", self.exts, width=24, hint="例如 jpg,shp")

    def text_field(self, parent, row, label, var, width, hint=""):
        frame = ttk.Frame(parent)
        frame.grid(row=row, column=0, sticky="ew", pady=3)
        ttk.Label(frame, text=label, width=20).pack(side="left")
        entry = ttk.Entry(frame, textvariable=var, width=width)
        entry.pack(side="left")
        self.editors.append(entry)
        if hint:
            ttk.Label(frame, text=hint).pack(side="left", padx=7)
        return frame

    def make_preview_table(self):
        frame = ttk.Frame(self)
        frame.grid(row=3, column=0, sticky="nsew")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        self.rowconfigure(3, weight=1)
        columns = ("source", "destination", "status", "reason")
        self.table = ttk.Treeview(frame, columns=columns, show="headings", height=5, style="Preview.Treeview")
        self.table.grid(row=0, column=0, sticky="nsew")
        for column, title, width in zip(columns, ("原名称", "目标位置", "状态", "匹配依据或原因"), (160, 275, 115, 245)):
            self.table.heading(column, text=title, anchor="w")
            self.table.column(column, width=width, minwidth=min(width, 70), stretch=column != "status")
        vertical = ttk.Scrollbar(frame, orient="vertical", command=self.table.yview)
        horizontal = ttk.Scrollbar(frame, orient="horizontal", command=self.table.xview)
        self.table.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        self.table.tag_configure("alternate", background="#f8fafc")
        self.table.tag_configure("unmatched", foreground="#92400e")
        self.table.tag_configure("conflict", foreground="#9f1239")
        self.table.tag_configure("invalid", foreground="#9f1239")
        self.table.tag_configure("failed", foreground="#9f1239")
        self.table.tag_configure("succeeded", foreground="#166534")
        vertical.grid(row=0, column=1, sticky="ns")
        horizontal.grid(row=1, column=0, sticky="ew")
        self.table.bind("<<TreeviewSelect>>", self.update_details)

    def inputs_changed(self, *_):
        self.clear_result()
        self.invalidate_plan()
        self.refresh_controls()

    def invalidate_plan(self, message="选择来源和处理方式，然后预览结果。"):
        self.plan = None
        self.result_plan = None
        self.outcomes.clear()
        self.ready_count = 0
        self.message.set(message)
        self.apply_filter()

    def refresh_controls(self):
        super().refresh_controls()
        self.preview_button.state(("disabled",) if self.app.busy else ("!disabled",))
        self.execute_button.state(("!disabled",) if not self.app.busy and self.ready_count else ("disabled",))
        self.preview_button.configure(style="Action.TButton" if self.ready_count else "Primary.Action.TButton")
        self.execute_button.configure(style="Primary.Action.TButton" if self.ready_count else "Action.TButton")
        if self.kind == "group":
            if self.mode.get() == "prefix":
                self.prefix_field.grid()
            else:
                self.prefix_field.grid_remove()
        elif self.action.get() == "copy":
            self.output_field.grid()
        else:
            self.output_field.grid_remove()

    def preview(self):
        if self.app.busy:
            return
        try:
            source = _validate_folder(self.source.get().strip())
            mode = self.mode.get()
            if self.kind == "group":
                prefix = 5
                if mode == "prefix":
                    value = self.prefix.get().strip()
                    if not value.isdecimal() or int(value) <= 0:
                        raise ValueError("前缀字符数必须是正整数。")
                    prefix = int(value)
                extensions = [part for part in re.split(r"[,，;；\s]+", self.exts.get().strip()) if part]

                def work(log, progress):
                    return self.app.backend.plan_group(source, mode=mode, prefix_len=prefix, exts=extensions)
            else:
                excel = _validate_excel(self.excel.get().strip())
                action = self.action.get()
                output = self.output.get().strip()
                if action == "copy" and not output:
                    raise ValueError("请选择复制到的输出目录。")
                output = _local_path(output) if action == "copy" else None
                planner = self.app.backend.plan_classify if self.kind == "classify" else self.app.backend.plan_rename

                def work(log, progress):
                    return planner(excel, source, mode=mode, action=action, out_dir=output, log=log)
        except ValueError as exc:
            self.message.set(str(exc))
            return

        self.filter.current(0)
        self.invalidate_plan()
        self.clear_result()
        self.app.run_job(self, "正在生成预览…", work, self.show_plan)

    def show_plan(self, plan):
        self.plan = plan
        counts = Counter(item.status for item in plan.items)
        self.ready_count = counts.get("ready", 0)
        unmatched = sum(self.is_unmatched(item) for item in plan.items)
        if plan.warnings:
            self.append_log([str(warning) for warning in plan.warnings])
        summary = f"待执行 {self.ready_count} · 未匹配 {unmatched} · 冲突 {counts.get('conflict', 0)}"
        if counts.get("skipped", 0) or counts.get("invalid", 0):
            summary += f" · 跳过 {counts.get('skipped', 0)} · 无效 {counts.get('invalid', 0)}"
        if plan.warnings:
            summary += f" · {len(plan.warnings)} 条提示，详见日志"
        self.message.set(summary if plan.items else "未找到可处理的项目。" + ("详情见日志。" if plan.warnings else ""))
        self.remember()
        self.apply_filter()

    @staticmethod
    def is_unmatched(item):
        return item.status == "unmatched" or getattr(item, "category", None) == "unmatched"

    def display_details(self, item):
        outcome = self.outcomes.get(id(item))
        return (outcome.status, outcome.reason) if outcome else (item.status, item.reason)

    def apply_filter(self, _event=None):
        wanted = self.filter.current()
        statuses = tuple(STATUS_LABELS)
        displayed = self.plan or self.result_plan
        items = displayed.items if displayed else ()
        if wanted > 0:
            selected = statuses[wanted - 1]
            if selected == "unmatched":
                items = tuple(item for item in items if self.is_unmatched(item))
            else:
                items = tuple(item for item in items if self.display_details(item)[0] == selected)
        self.visible_items = items
        self.page_index = 0
        self.render_page()

    def change_page(self, offset):
        self.page_index += offset
        self.render_page()

    def render_page(self):
        self.table.delete(*self.table.get_children())
        self.row_items.clear()
        self.details.set("")
        displayed = self.plan or self.result_plan
        output_dir = displayed.output_dir if displayed else None
        start = self.page_index * PAGE_SIZE
        for index, item in enumerate(self.visible_items[start:start + PAGE_SIZE]):
            destination = item.destination or "—"
            if item.destination and output_dir:
                try:
                    destination = str(Path(item.destination).relative_to(output_dir))
                except ValueError:
                    pass
            state, reason = self.display_details(item)
            status = STATUS_LABELS.get(state, state)
            if state == "ready" and self.is_unmatched(item):
                status = "待归入整理失败"
                state = "unmatched"
            tags = (state, "alternate") if index % 2 else (state,)
            row = self.table.insert("", "end", values=(Path(item.source).name, destination, status, reason), tags=tags)
            self.row_items[row] = item
        total = (len(self.visible_items) + PAGE_SIZE - 1) // PAGE_SIZE
        self.page_label.configure(text=f"{self.page_index + 1} / {total}" if total else "0 / 0")
        self.page_prev.state(("!disabled",) if self.page_index > 0 else ("disabled",))
        self.page_next.state(("!disabled",) if self.page_index + 1 < total else ("disabled",))

    def update_details(self, _event):
        selection = self.table.selection()
        item = self.row_items.get(selection[0]) if selection else None
        if item:
            text = f"来源：{item.source}\n目标：{item.destination or '—'}"
            _, reason = self.display_details(item)
            if reason:
                text += f"\n{reason}"
        else:
            text = ""
        self.details.set(text)

    def execute(self):
        if self.app.busy or self.plan is None or not self.ready_count:
            return
        plan = self.plan
        mutates_source = self.kind == "group" or self.action.get() == "move"
        if mutates_source:
            if not messagebox.askyesno("执行预览结果",
                                       f"将修改源文件夹中的 {self.ready_count} 项。继续执行吗？",
                                       parent=self.app.root):
                return
        self.plan = None
        self.result_plan = plan
        self.ready_count = 0

        def work(log, progress):
            return self.app.backend.execute_plan(plan, log=log, progress=progress)

        self.app.run_job(self, "正在执行…", work, self.show_execution, writes=True)

    def show_execution(self, result):
        self.outcomes = {id(outcome.item): outcome for outcome in result.outcomes}
        self.apply_filter()
        skipped = f"跳过 {result.skipped} 项"
        if result.conflicts:
            skipped += f"（冲突 {result.conflicts} 项）"
        self.message.set(f"已完成 {result.succeeded} 项 · {skipped} · 失败 {result.failed} 项")
        if result.report_error:
            self.append_log([str(result.report_error)])
            self.message.set(self.message.get() + " · 报告生成失败，详见日志")
        self.show_results(result.output_dir, result.report_path, result.journal_path)

    def show_error(self, error):
        self.invalidate_plan()
        super().show_error(error)


class ScanPage(ToolPage):
    title = "目录清单"

    def __init__(self, app, parent):
        super().__init__(app, parent)
        self.rowconfigure(2, weight=1)
        form = ttk.Frame(self)
        form.grid(row=0, column=0, sticky="ew")
        form.columnconfigure(0, weight=1)
        self.source, _ = self.path_field(form, 0, "扫描文件夹", "folder", "scan_dir")
        self.compare, _ = self.path_field(form, 1, "比对 Excel（可选）", "excel", "scan_compare")
        self.output, _ = self.path_field(form, 2, "保存位置（可选）", "save")
        ttk.Label(form, text="留空时在扫描文件夹中保存带时间戳的清单。", justify="left").grid(
            row=3, column=0, sticky="w", pady=(4, 0),
        )
        self.scan_button = ttk.Button(self, text="生成目录清单", style="Primary.Action.TButton", command=self.scan)
        self.scan_button.grid(row=1, column=0, sticky="w", pady=(9, 0))
        self.log_widget(4)
        self.status_widgets(3)
        for var in (self.source, self.compare, self.output):
            var.trace_add("write", self.inputs_changed)
        self.inputs_changed()

    def inputs_changed(self, *_):
        self.clear_result()
        self.message.set("生成含层级路径、类型和文件大小的 Excel 清单。")

    def refresh_controls(self):
        super().refresh_controls()
        self.scan_button.state(("disabled",) if self.app.busy else ("!disabled",))

    def scan(self):
        if self.app.busy:
            return
        try:
            source = _validate_folder(self.source.get().strip())
            compare = _validate_excel(self.compare.get().strip(), optional=True)
            output = self.output.get().strip()
            output = _local_path(output) if output else None
            if output and Path(output).suffix.lower() != ".xlsx":
                raise ValueError("清单保存位置必须使用 .xlsx 扩展名。")
            if output and not os.path.isdir(os.path.dirname(output)):
                raise ValueError("清单保存位置的上级文件夹不存在。")
            if output and compare and os.path.exists(output) and os.path.samefile(output, compare):
                raise ValueError("清单保存位置不能覆盖比对工作簿。")
            if output and os.path.isdir(output):
                raise ValueError("清单保存位置必须是文件。")
        except (ValueError, OSError) as exc:
            self.message.set(str(exc))
            return
        if output and os.path.exists(output):
            if not messagebox.askyesno("覆盖清单", f"此文件已存在。要替换它吗？\n{output}", parent=self.app.root):
                return
        self.remember()
        self.clear_result()

        def work(log, progress):
            return self.app.backend.generate_listing(source, output, compare, log=log)

        self.app.run_job(self, "正在生成目录清单…", work, self.show_export, writes=True)

    def show_export(self, file):
        self.message.set(f"清单已生成：{Path(file).name}")
        self.show_results(Path(file).parent, file)


def run_gui(backend):
    root = tk.Tk()
    FolderTidyApp(root, backend)
    root.mainloop()
