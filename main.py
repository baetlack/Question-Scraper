#!/usr/bin/env python
# -*- coding: utf-8 -*-

"""题库抓取工具 - GUI 主程序。"""

import contextlib
import hashlib
import json
import os
import queue
import subprocess
import sys
import threading
import traceback
from datetime import datetime
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk


APP_NAME = "题库抓取工具"
APP_VERSION = "7.0 能力增强版"
AUTHOR_NAME = "昊炀BAETLACK"
AUTHOR_TEXT = f"作者：{AUTHOR_NAME}"


class QueueWriter:
    """把后台线程的 print 输出安全转发到 GUI 日志队列。"""

    def __init__(self, event_queue):
        self.event_queue = event_queue
        self._buffer = ""

    def write(self, text):
        if not text:
            return 0
        self._buffer += str(text).replace("\r", "")
        while "\n" in self._buffer:
            line, self._buffer = self._buffer.split("\n", 1)
            if line.strip():
                self.event_queue.put(("log", line))
        return len(text)

    def flush(self):
        if self._buffer.strip():
            self.event_queue.put(("log", self._buffer))
        self._buffer = ""


class QuestionScraperGUI:
    def __init__(self, root):
        self.root = root
        self.root.title(f"{APP_NAME}  ·  {APP_VERSION}")
        self.root.geometry("1160x900")
        self.root.minsize(900, 680)

        self.user_data_dir = Path.home() / APP_NAME
        self.user_data_dir.mkdir(parents=True, exist_ok=True)
        self.config_file = self.user_data_dir / "config.json"
        self.config = self.load_config()

        self.event_queue = queue.Queue()
        self.worker_thread = None
        self.environment_thread = None
        self.login_event = None
        self.stop_event = None
        self.scraper = None
        self.running = False
        self.checking_environment = False
        self.waiting_for_login = False
        self.had_error = False
        self.run_summary = None
        self.resume_checkpoint = False
        self.resume_target_question = 1
        self.close_when_finished = False
        self.pending_task = None
        self.current_log_file = None
        self.last_log_file = None
        self.result_records = {}

        self.url_var = tk.StringVar(value=self.config.get("last_url", ""))
        self.total_var = tk.StringVar(value=str(self.config.get("last_total", 20)))
        self.save_path_var = tk.StringVar(value=self.config.get("save_path", self.default_save_path()))
        self.status_var = tk.StringVar(value="就绪")
        self.progress_text_var = tk.StringVar(value="0 / 0")
        self.env_status_var = tk.StringVar(value="未检测")
        self.processed_var = tk.StringVar(value="0")
        self.success_var = tk.StringVar(value="0")
        self.failed_var = tk.StringVar(value="0")
        self.success_rate_var = tk.StringVar(value="0%")
        self.log_file_var = tk.StringVar(value="日志：尚未开始")
        self.export_excel_var = tk.BooleanVar(value=bool(self.config.get("export_excel", True)))
        self.export_word_var = tk.BooleanVar(value=bool(self.config.get("export_word", True)))
        self.export_json_var = tk.BooleanVar(value=bool(self.config.get("export_json", True)))
        self.capture_images_var = tk.BooleanVar(value=bool(self.config.get("capture_images", True)))
        self.capture_formulas_var = tk.BooleanVar(value=bool(self.config.get("capture_formulas", True)))
        self.capture_analysis_var = tk.BooleanVar(value=bool(self.config.get("capture_analysis", True)))

        self._configure_style()
        self._build_ui()
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.root.after(100, self._process_events)

    @staticmethod
    def default_save_path():
        documents = Path.home() / "Documents"
        root = documents if documents.exists() else Path.home()
        return str(root / "题库抓取结果")

    def load_config(self):
        defaults = {
            "last_url": "",
            "last_total": 20,
            "save_path": self.default_save_path(),
            "export_excel": True,
            "export_word": True,
            "export_json": True,
            "capture_images": True,
            "capture_formulas": True,
            "capture_analysis": True,
        }
        if not self.config_file.exists():
            return defaults
        try:
            with self.config_file.open("r", encoding="utf-8") as f:
                data = json.load(f)
            defaults.update({k: data.get(k, v) for k, v in defaults.items()})
        except (OSError, json.JSONDecodeError):
            pass
        return defaults

    def save_config(self, url, total, save_path):
        self.config = {
            "last_url": url,
            "last_total": total,
            "save_path": str(save_path),
            "export_excel": bool(self.export_excel_var.get()),
            "export_word": bool(self.export_word_var.get()),
            "export_json": bool(self.export_json_var.get()),
            "capture_images": bool(self.capture_images_var.get()),
            "capture_formulas": bool(self.capture_formulas_var.get()),
            "capture_analysis": bool(self.capture_analysis_var.get()),
        }
        try:
            with self.config_file.open("w", encoding="utf-8") as f:
                json.dump(self.config, f, ensure_ascii=False, indent=2)
        except OSError as exc:
            self.append_log(f"⚠️ 配置保存失败: {exc}")

    def _configure_style(self):
        style = ttk.Style(self.root)
        available = style.theme_names()
        if sys.platform.startswith("win") and "vista" in available:
            style.theme_use("vista")
        elif "clam" in available:
            style.theme_use("clam")

        style.configure("Title.TLabel", font=("Segoe UI", 20, "bold"))
        style.configure("Subtitle.TLabel", font=("Segoe UI", 10))
        style.configure("Section.TLabelframe.Label", font=("Segoe UI", 10, "bold"))
        style.configure("Field.TLabel", font=("Segoe UI", 9))
        style.configure("Status.TLabel", font=("Segoe UI", 9, "bold"))
        style.configure("StatValue.TLabel", font=("Segoe UI", 16, "bold"))
        style.configure("StatName.TLabel", font=("Segoe UI", 9))
        style.configure("Primary.TButton", font=("Segoe UI", 10, "bold"), padding=(18, 9))
        style.configure("Action.TButton", font=("Segoe UI", 9), padding=(12, 8))

    def _build_ui(self):
        outer = ttk.Frame(self.root, padding=(22, 18, 22, 14))
        outer.pack(fill="both", expand=True)

        header = ttk.Frame(outer)
        header.pack(fill="x", pady=(0, 12))
        ttk.Label(header, text=APP_NAME, style="Title.TLabel").pack(anchor="w")
        ttk.Label(
            header,
            text="稳定续抓 · 图片/公式 · 多题型 · 解析抓取 · Excel/Word/JSON",
            style="Subtitle.TLabel",
        ).pack(anchor="w", pady=(3, 0))

        settings = ttk.LabelFrame(outer, text="抓取设置", style="Section.TLabelframe", padding=12)
        settings.pack(fill="x")
        settings.columnconfigure(1, weight=1)

        ttk.Label(settings, text="题库网址", style="Field.TLabel").grid(row=0, column=0, sticky="w", padx=(0, 12), pady=6)
        self.url_entry = ttk.Entry(settings, textvariable=self.url_var)
        self.url_entry.grid(row=0, column=1, columnspan=4, sticky="ew", pady=6)

        ttk.Label(settings, text="抓取题数", style="Field.TLabel").grid(row=1, column=0, sticky="w", padx=(0, 12), pady=6)
        self.total_spinbox = ttk.Spinbox(settings, from_=1, to=500, textvariable=self.total_var, width=12)
        self.total_spinbox.grid(row=1, column=1, sticky="w", pady=6)
        ttk.Label(settings, text="范围：1–500 题", style="Subtitle.TLabel").grid(row=1, column=2, sticky="w", padx=(12, 20), pady=6)

        ttk.Label(settings, text="Chrome 环境", style="Field.TLabel").grid(row=1, column=3, sticky="e", padx=(0, 8), pady=6)
        ttk.Label(settings, textvariable=self.env_status_var, style="Status.TLabel").grid(row=1, column=4, sticky="w", pady=6)

        ttk.Label(settings, text="保存目录", style="Field.TLabel").grid(row=2, column=0, sticky="w", padx=(0, 12), pady=6)
        self.path_entry = ttk.Entry(settings, textvariable=self.save_path_var)
        self.path_entry.grid(row=2, column=1, columnspan=3, sticky="ew", pady=6)
        self.browse_button = ttk.Button(settings, text="浏览…", command=self.choose_directory)
        self.browse_button.grid(row=2, column=4, sticky="e", padx=(10, 0), pady=6)

        ttk.Label(settings, text="输出格式", style="Field.TLabel").grid(row=3, column=0, sticky="w", padx=(0, 12), pady=6)
        export_box = ttk.Frame(settings)
        export_box.grid(row=3, column=1, columnspan=4, sticky="w", pady=6)
        self.export_excel_check = ttk.Checkbutton(export_box, text="Excel", variable=self.export_excel_var)
        self.export_word_check = ttk.Checkbutton(export_box, text="Word", variable=self.export_word_var)
        self.export_json_check = ttk.Checkbutton(export_box, text="JSON", variable=self.export_json_var)
        for widget in (self.export_excel_check, self.export_word_check, self.export_json_check): widget.pack(side="left", padx=(0, 18))

        ttk.Label(settings, text="内容增强", style="Field.TLabel").grid(row=4, column=0, sticky="w", padx=(0, 12), pady=6)
        feature_box = ttk.Frame(settings)
        feature_box.grid(row=4, column=1, columnspan=4, sticky="w", pady=6)
        self.capture_images_check = ttk.Checkbutton(feature_box, text="保存题目/选项图片", variable=self.capture_images_var)
        self.capture_formulas_check = ttk.Checkbutton(feature_box, text="提取公式", variable=self.capture_formulas_var)
        self.capture_analysis_check = ttk.Checkbutton(feature_box, text="抓取答案解析", variable=self.capture_analysis_var)
        for widget in (self.capture_images_check, self.capture_formulas_check, self.capture_analysis_check): widget.pack(side="left", padx=(0, 18))

        note = ttk.Label(
            settings,
            text="支持单选、多选、判断、填空、简答等题型识别。图片保存到本地 media 文件夹；Word 尽量直接嵌入图片，Excel 记录路径，JSON 保留结构化媒体与公式信息。",
            style="Subtitle.TLabel",
            wraplength=1000,
            justify="left",
        )
        note.grid(row=5, column=0, columnspan=5, sticky="w", pady=(7, 0))

        actions = ttk.Frame(outer)
        actions.pack(fill="x", pady=(12, 10))

        self.start_button = ttk.Button(actions, text="启动浏览器", style="Primary.TButton", command=self.on_primary_action)
        self.start_button.pack(side="left")

        self.stop_button = ttk.Button(actions, text="停止", style="Action.TButton", command=self.stop_scraping, state="disabled")
        self.stop_button.pack(side="left", padx=(9, 0))

        self.env_button = ttk.Button(actions, text="检测 Chrome", style="Action.TButton", command=self.manual_environment_check)
        self.env_button.pack(side="left", padx=(9, 0))

        self.open_folder_button = ttk.Button(actions, text="打开输出目录", style="Action.TButton", command=self.open_output_folder)
        self.open_folder_button.pack(side="left", padx=(9, 0))

        progress_box = ttk.LabelFrame(outer, text="运行状态", style="Section.TLabelframe", padding=12)
        progress_box.pack(fill="x", pady=(0, 10))
        progress_box.columnconfigure(0, weight=1)

        status_line = ttk.Frame(progress_box)
        status_line.grid(row=0, column=0, sticky="ew")
        ttk.Label(status_line, textvariable=self.status_var, style="Status.TLabel").pack(side="left")
        ttk.Label(status_line, textvariable=self.progress_text_var, style="Subtitle.TLabel").pack(side="right")

        self.progress = ttk.Progressbar(progress_box, mode="determinate", maximum=100, value=0)
        self.progress.grid(row=1, column=0, sticky="ew", pady=(8, 10))

        stats = ttk.Frame(progress_box)
        stats.grid(row=2, column=0, sticky="ew")
        for col in range(4):
            stats.columnconfigure(col, weight=1)
        self._stat_block(stats, 0, "已处理", self.processed_var)
        self._stat_block(stats, 1, "成功", self.success_var)
        self._stat_block(stats, 2, "失败", self.failed_var)
        self._stat_block(stats, 3, "成功率", self.success_rate_var)

        self.notebook = ttk.Notebook(outer)
        self.notebook.pack(fill="both", expand=True)

        preview_tab = ttk.Frame(self.notebook, padding=8)
        log_tab = ttk.Frame(self.notebook, padding=8)
        self.notebook.add(preview_tab, text="抓取结果预览")
        self.notebook.add(log_tab, text="运行日志")

        self._build_preview_tab(preview_tab)
        self._build_log_tab(log_tab)

        footer = ttk.Frame(outer)
        footer.pack(fill="x", pady=(9, 0))
        ttk.Label(
            footer,
            text=f"{APP_VERSION}  ·  {AUTHOR_TEXT}",
            style="Subtitle.TLabel",
        ).pack(side="left")
        ttk.Label(footer, textvariable=self.log_file_var, style="Subtitle.TLabel").pack(side="left", padx=(18, 0))
        ttk.Button(footer, text="关于", command=self.show_about).pack(side="right")
        self.open_log_button = ttk.Button(footer, text="打开日志", command=self.open_log_file, state="disabled")
        self.open_log_button.pack(side="right", padx=(0, 8))

        self.append_log("✅ 程序已启动。填写参数后可先检测 Chrome，或直接启动任务。", persist=False)

    def _stat_block(self, parent, column, title, variable):
        frame = ttk.Frame(parent, padding=(8, 2))
        frame.grid(row=0, column=column, sticky="ew")
        ttk.Label(frame, textvariable=variable, style="StatValue.TLabel").pack()
        ttk.Label(frame, text=title, style="StatName.TLabel").pack()

    def _build_preview_tab(self, parent):
        parent.rowconfigure(0, weight=1)
        parent.columnconfigure(0, weight=1)
        columns = ("number", "status", "type", "stem", "answer", "analysis", "media", "error")
        self.preview_tree = ttk.Treeview(parent, columns=columns, show="headings", selectmode="browse")
        headings = {
            "number": "序号",
            "status": "状态",
            "type": "题型",
            "stem": "题目",
            "answer": "答案",
            "analysis": "解析",
            "media": "媒体",
            "error": "错误信息",
        }
        widths = {
            "number": 58,
            "status": 70,
            "type": 88,
            "stem": 410,
            "answer": 120,
            "analysis": 180,
            "media": 80,
            "error": 180,
        }
        for name in columns:
            self.preview_tree.heading(name, text=headings[name])
            self.preview_tree.column(name, width=widths[name], minwidth=45, anchor="w", stretch=name in ("stem", "analysis", "error"))
        self.preview_tree.column("number", anchor="center", stretch=False)
        self.preview_tree.column("status", anchor="center", stretch=False)
        self.preview_tree.column("type", anchor="center", stretch=False)

        vbar = ttk.Scrollbar(parent, orient="vertical", command=self.preview_tree.yview)
        hbar = ttk.Scrollbar(parent, orient="horizontal", command=self.preview_tree.xview)
        self.preview_tree.configure(yscrollcommand=vbar.set, xscrollcommand=hbar.set)
        self.preview_tree.grid(row=0, column=0, sticky="nsew")
        vbar.grid(row=0, column=1, sticky="ns")
        hbar.grid(row=1, column=0, sticky="ew")
        self.preview_tree.bind("<Double-1>", self.show_selected_result)

        hint = ttk.Label(parent, text="双击某一行可查看完整题目、选项、答案、解析、公式和图片路径。", style="Subtitle.TLabel")
        hint.grid(row=2, column=0, sticky="w", pady=(6, 0))

    def _build_log_tab(self, parent):
        parent.rowconfigure(0, weight=1)
        parent.columnconfigure(0, weight=1)
        self.log_text = tk.Text(
            parent,
            height=14,
            wrap="word",
            state="disabled",
            font=("Consolas", 9),
            relief="flat",
            padx=8,
            pady=8,
        )
        self.log_text.grid(row=0, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(parent, orient="vertical", command=self.log_text.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.log_text.configure(yscrollcommand=scrollbar.set)

        tools = ttk.Frame(parent)
        tools.grid(row=1, column=0, sticky="ew", pady=(7, 0))
        ttk.Button(tools, text="清空界面日志", command=self.clear_log).pack(side="right")
        ttk.Label(tools, text="清空这里只影响界面，不会删除磁盘日志文件。", style="Subtitle.TLabel").pack(side="left")

    def append_log(self, text, persist=True):
        text = str(text).replace("\r", "").strip("\n")
        if not text:
            return
        now = datetime.now()
        display_time = now.strftime("%H:%M:%S")
        file_time = now.strftime("%Y-%m-%d %H:%M:%S")
        lines = text.splitlines() or [text]

        self.log_text.configure(state="normal")
        for line in lines:
            self.log_text.insert("end", f"[{display_time}] {line}\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

        if persist and self.current_log_file:
            try:
                with Path(self.current_log_file).open("a", encoding="utf-8") as f:
                    for line in lines:
                        f.write(f"[{file_time}] {line}\n")
            except OSError:
                pass

    def clear_log(self):
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

    def _create_run_log(self, save_path, url, total):
        log_dir = Path(save_path) / "logs"
        log_dir.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:-3]
        path = log_dir / f"题库抓取_{stamp}.log"
        self.current_log_file = path
        self.last_log_file = path
        self.log_file_var.set(f"日志：{path.name}")
        self.open_log_button.configure(state="normal")
        with path.open("w", encoding="utf-8") as f:
            f.write(f"{APP_NAME} - {APP_VERSION}\n")
            f.write(f"{AUTHOR_TEXT}\n")
            f.write(f"开始时间：{datetime.now().isoformat(timespec='seconds')}\n")
            f.write(f"题库网址：{url}\n")
            f.write(f"计划题数：{total}\n")
            f.write(f"输出目录：{save_path}\n")
            f.write("=" * 72 + "\n")
        return path

    def open_log_file(self):
        path = self.last_log_file or self.current_log_file
        if not path or not Path(path).exists():
            messagebox.showinfo("运行日志", "当前还没有可打开的日志文件。", parent=self.root)
            return
        self._open_path(Path(path))

    def show_about(self):
        messagebox.showinfo(
            "关于",
            f"{APP_NAME}\n"
            f"版本：{APP_VERSION}\n"
            f"{AUTHOR_TEXT}\n\n"
            "自动保存 · 断点续抓 · 失败重试 · 实时结果预览\n"
            "成功/失败统计 · 独立运行日志 · Chrome 环境检测\n"
            "图片/公式 · 多题型 · 解析抓取 · Excel/Word/JSON",
            parent=self.root,
        )

    def choose_directory(self):
        initial = self.save_path_var.get().strip() or self.default_save_path()
        selected = filedialog.askdirectory(
            title="选择题库保存目录",
            initialdir=initial if Path(initial).exists() else str(Path.home()),
        )
        if selected:
            self.save_path_var.set(selected)

    @staticmethod
    def _open_path(path):
        path = Path(path)
        if sys.platform.startswith("win"):
            os.startfile(str(path))  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(path)])
        else:
            subprocess.Popen(["xdg-open", str(path)])

    def open_output_folder(self):
        path = Path(self.save_path_var.get().strip() or self.default_save_path()).expanduser()
        try:
            path.mkdir(parents=True, exist_ok=True)
            self._open_path(path)
        except Exception as exc:
            messagebox.showerror("无法打开目录", f"无法打开输出目录：\n{exc}", parent=self.root)

    def validate_inputs(self):
        url = self.url_var.get().strip()
        if not url.startswith(("http://", "https://")):
            messagebox.showwarning("网址不正确", "请输入以 http:// 或 https:// 开头的题库网址。", parent=self.root)
            self.url_entry.focus_set()
            return None

        try:
            total = int(self.total_var.get().strip())
        except ValueError:
            total = 0
        if not 1 <= total <= 500:
            messagebox.showwarning("题数不正确", "抓取题数必须是 1–500 之间的整数。", parent=self.root)
            self.total_spinbox.focus_set()
            return None

        raw_path = self.save_path_var.get().strip() or self.default_save_path()
        save_path = Path(raw_path).expanduser().resolve()
        try:
            save_path.mkdir(parents=True, exist_ok=True)
            test_file = save_path / ".write_test.tmp"
            test_file.write_text("ok", encoding="utf-8")
            test_file.unlink(missing_ok=True)
        except OSError as exc:
            messagebox.showerror("保存目录不可用", f"无法创建、访问或写入保存目录：\n{exc}", parent=self.root)
            return None

        if not any((self.export_excel_var.get(), self.export_word_var.get(), self.export_json_var.get())):
            messagebox.showwarning("输出格式", "请至少选择一种输出格式：Excel、Word 或 JSON。", parent=self.root)
            return None

        options = {
            "export_formats": [name for name, enabled in (("excel", self.export_excel_var.get()), ("word", self.export_word_var.get()), ("json", self.export_json_var.get())) if enabled],
            "capture_images": bool(self.capture_images_var.get()),
            "capture_formulas": bool(self.capture_formulas_var.get()),
            "capture_analysis": bool(self.capture_analysis_var.get()),
        }
        return url, total, save_path, options

    @staticmethod
    def checkpoint_path(save_path, url):
        digest = hashlib.sha1(url.encode("utf-8", errors="ignore")).hexdigest()[:10]
        return Path(save_path) / f"_题库抓取断点_{digest}.json"

    def read_checkpoint_metadata(self, save_path, url):
        path = self.checkpoint_path(save_path, url)
        if not path.exists():
            return None, path
        try:
            with path.open("r", encoding="utf-8") as f:
                data = json.load(f)
            if data.get("task_url") != url or data.get("status") == "completed":
                return None, path
            if not isinstance(data.get("questions_data"), list):
                raise ValueError("断点缺少 questions_data")
            if not data.get("questions_data"):
                return None, path
            return data, path
        except (OSError, json.JSONDecodeError, ValueError) as exc:
            self.append_log(f"⚠️ 检测到无法读取的断点文件：{exc}")
            return None, path

    def choose_resume_mode(self, url, total, save_path):
        checkpoint, checkpoint_path = self.read_checkpoint_metadata(save_path, url)
        if not checkpoint:
            return False, total, 1

        completed = len(checkpoint.get("questions_data", []))
        try:
            next_question = max(1, int(checkpoint.get("next_question") or completed + 1))
            old_total = max(completed, int(checkpoint.get("total_questions") or total))
        except (TypeError, ValueError) as exc:
            self.append_log(f"⚠️ 断点元数据异常，将忽略该断点：{exc}")
            return False, total, 1
        status_map = {
            "stopped": "上次手动停止",
            "interrupted": "上次中途中断",
            "error": "上次异常退出",
            "running": "上次未正常结束",
        }
        status_text = status_map.get(checkpoint.get("status"), "存在未完成任务")

        answer = messagebox.askyesnocancel(
            "发现未完成任务",
            f"检测到这个题库的断点记录。\n\n"
            f"状态：{status_text}\n"
            f"已保存：{completed} 条\n"
            f"下一题：第 {next_question} 题\n"
            f"原计划：{old_total} 题\n\n"
            "选择“是”继续上次任务；\n"
            "选择“否”放弃旧断点并从第 1 题重新抓取；\n"
            "选择“取消”返回。",
            parent=self.root,
        )
        if answer is None:
            return None, total, 1
        if answer:
            return True, old_total, next_question

        try:
            checkpoint_path.unlink(missing_ok=True)
            self.append_log("🗑️ 已放弃旧断点，本次将从第 1 题重新开始。")
        except OSError as exc:
            messagebox.showerror("无法清理旧断点", f"旧断点文件无法删除：\n{exc}", parent=self.root)
            return None, total, 1
        return False, total, 1

    def on_primary_action(self):
        if self.waiting_for_login and self.running:
            self.confirm_login()
        elif not self.running and not self.checking_environment:
            self.start_scraping()

    def start_scraping(self):
        values = self.validate_inputs()
        if not values:
            return
        url, total, save_path, options = values
        resume_choice, total, resume_target = self.choose_resume_mode(url, total, save_path)
        if resume_choice is None:
            return

        self.resume_checkpoint = bool(resume_choice)
        self.resume_target_question = resume_target
        if self.resume_checkpoint:
            self.total_var.set(str(total))
        self.save_config(url, total, save_path)

        self.running = True
        self.waiting_for_login = False
        self.had_error = False
        self.run_summary = None
        self.login_event = threading.Event()
        self.stop_event = threading.Event()
        self.scraper = None
        self.pending_task = (url, total, str(save_path), options)
        self._reset_preview_and_stats()

        try:
            self._create_run_log(save_path, url, total)
        except OSError as exc:
            self.running = False
            self.pending_task = None
            messagebox.showerror("日志创建失败", f"无法创建运行日志：\n{exc}", parent=self.root)
            return

        initial_progress = max(0, resume_target - 1) if self.resume_checkpoint else 0
        self.progress.configure(value=initial_progress, maximum=max(1, total))
        self.progress_text_var.set(f"{initial_progress} / {total}")
        self.status_var.set("正在检查 Chrome 环境…")
        self.start_button.configure(text="正在检查环境…", state="disabled")
        self.stop_button.configure(state="disabled")
        self.env_button.configure(state="disabled")
        self._set_inputs_enabled(False)

        self.append_log("─" * 56)
        self.append_log(f"🚀 任务开始：计划抓取 {total} 题")
        self.append_log(f"📁 输出目录：{save_path}")
        self.append_log(f"🧾 独立运行日志：{self.current_log_file}")
        self.append_log(f"📦 输出格式：{' / '.join(x.upper() for x in options['export_formats'])}")
        self.append_log(f"🧠 内容增强：图片={options['capture_images']}，公式={options['capture_formulas']}，解析={options['capture_analysis']}")
        if self.resume_checkpoint:
            self.append_log(f"♻️ 已选择断点续抓：恢复目标为第 {resume_target} 题。")
        else:
            self.append_log("🛡️ 稳定性功能：每题断点、每 10 题自动保存、失败最多重试 3 次。")
        self.append_log("🔎 正在进行 Chrome + Selenium 启动前检测…")
        self._start_environment_check(for_task=True)

    def manual_environment_check(self):
        if self.running or self.checking_environment:
            return
        self.status_var.set("正在检测 Chrome 环境…")
        self.env_status_var.set("检测中…")
        self.env_button.configure(state="disabled")
        self.start_button.configure(state="disabled")
        self.append_log("🔎 开始手动检测 Chrome 环境。", persist=False)
        self._start_environment_check(for_task=False)

    def _start_environment_check(self, for_task):
        if self.checking_environment:
            return
        self.checking_environment = True
        self.environment_thread = threading.Thread(
            target=self._environment_worker,
            args=(for_task,),
            daemon=True,
            name="ChromeEnvironmentCheck",
        )
        self.environment_thread.start()

    def _environment_worker(self, for_task):
        try:
            from chrome_env import check_chrome_environment
            result = check_chrome_environment(launch_test=True)
        except Exception as exc:
            result = {
                "ok": False,
                "message": f"环境检测程序异常：{type(exc).__name__}: {exc}",
                "details": [traceback.format_exc()],
            }
        self.event_queue.put(("env_result", (for_task, result)))

    def _handle_environment_result(self, for_task, result):
        self.checking_environment = False
        ok = bool(result.get("ok"))
        details = result.get("details") or []
        for line in details:
            self.append_log(f"  {line}", persist=for_task)
        message = result.get("message") or ("环境检测通过" if ok else "环境检测失败")
        self.append_log(("✅ " if ok else "❌ ") + message, persist=for_task)

        chrome_version = result.get("browser_version") or result.get("chrome_version") or ""
        if ok:
            self.env_status_var.set(f"正常 · Chrome {chrome_version}" if chrome_version else "正常")
        else:
            self.env_status_var.set("异常")

        if not for_task:
            self.status_var.set("环境检测通过" if ok else "环境检测失败")
            self.env_button.configure(state="normal")
            self.start_button.configure(state="normal")
            if ok:
                messagebox.showinfo("Chrome 环境检测", message, parent=self.root)
            else:
                self.notebook.select(1)
                messagebox.showerror("Chrome 环境检测失败", message, parent=self.root)
            return

        if self.stop_event and self.stop_event.is_set():
            self._abort_before_scraper("已取消")
            return

        if not ok:
            self.notebook.select(1)
            messagebox.showerror(
                "Chrome 环境检测失败",
                f"{message}\n\n详细信息已写入本次运行日志。",
                parent=self.root,
            )
            self._abort_before_scraper("Chrome 环境异常")
            return

        if not self.pending_task:
            self._abort_before_scraper("任务参数已失效")
            return
        self._start_scraper_worker(*self.pending_task)

    def _abort_before_scraper(self, status_text):
        self.running = False
        self.waiting_for_login = False
        self.pending_task = None
        self.status_var.set(status_text)
        self.start_button.configure(text="重新开始", state="normal")
        self.stop_button.configure(state="disabled")
        self.env_button.configure(state="normal")
        self._set_inputs_enabled(True)
        self.append_log(f"⏹ 任务在浏览器启动前结束：{status_text}")
        if self.close_when_finished and self.root.winfo_exists():
            self.root.after(120, self.root.destroy)

    def _start_scraper_worker(self, url, total, save_path, options):
        self.status_var.set("环境正常，正在启动 Chrome…")
        self.start_button.configure(text="正在启动浏览器…", state="disabled")
        self.stop_button.configure(state="normal")
        self.append_log("✅ 启动前检测通过，正在打开正式抓取用的 Chrome。")
        self.worker_thread = threading.Thread(
            target=self._worker,
            args=(url, total, save_path, options),
            daemon=True,
            name="QuestionScraperWorker",
        )
        self.worker_thread.start()

    def _worker(self, url, total, save_path, options):
        writer = QueueWriter(self.event_queue)
        try:
            with contextlib.redirect_stdout(writer), contextlib.redirect_stderr(writer):
                try:
                    from scraper import QuestionScraper
                except ImportError as exc:
                    raise RuntimeError("缺少运行依赖。源码运行请先执行：pip install -r requirements.txt") from exc

                scraper = QuestionScraper(
                    headless=False,
                    save_path=save_path,
                    wait_timeout=8,
                    login_event=self.login_event,
                    stop_event=self.stop_event,
                    login_ready_callback=lambda target=1: self.event_queue.put(("login_ready", target)),
                    progress_callback=lambda current, planned: self.event_queue.put(("progress", (current, planned))),
                    result_callback=lambda data: self.event_queue.put(("result", data)),
                    max_retries=3,
                    autosave_interval=10,
                    resume_checkpoint=self.resume_checkpoint,
                    export_formats=options.get("export_formats"),
                    capture_images=options.get("capture_images", True),
                    capture_formulas=options.get("capture_formulas", True),
                    capture_analysis=options.get("capture_analysis", True),
                )
                self.scraper = scraper
                summary = scraper.scrape_questions(url, total)
                self.event_queue.put(("summary", summary))
        except Exception as exc:
            self.event_queue.put(("error", (str(exc), traceback.format_exc())))
        finally:
            writer.flush()
            self.event_queue.put(("finished", None))

    def confirm_login(self):
        if not self.login_event or not self.running:
            return
        self.waiting_for_login = False
        self.status_var.set("正在抓取题目…")
        self.start_button.configure(text="抓取中…", state="disabled")
        self.append_log("▶ 已确认登录，开始自动抓取。")
        self.login_event.set()

    def stop_scraping(self):
        if not self.running:
            return
        if not messagebox.askyesno("停止抓取", "确定要停止当前抓取任务吗？\n已抓取的数据仍会尝试保存。", parent=self.root):
            return
        self.append_log("⏹ 正在停止任务…")
        self.status_var.set("正在停止…")
        self.stop_button.configure(state="disabled")
        if self.stop_event:
            self.stop_event.set()
        if self.login_event:
            self.login_event.set()

    def _set_inputs_enabled(self, enabled):
        state = "normal" if enabled else "disabled"
        self.url_entry.configure(state=state)
        self.total_spinbox.configure(state=state)
        self.path_entry.configure(state=state)
        self.browse_button.configure(state=state)
        for widget in (self.export_excel_check, self.export_word_check, self.export_json_check, self.capture_images_check, self.capture_formulas_check, self.capture_analysis_check):
            widget.configure(state=state)

    def _reset_preview_and_stats(self):
        self.result_records = {}
        for item in self.preview_tree.get_children():
            self.preview_tree.delete(item)
        self._refresh_stats()

    @staticmethod
    def _preview_text(value, limit=160):
        text = " ".join(str(value or "").split())
        return text if len(text) <= limit else text[: limit - 1] + "…"

    def _handle_result(self, data):
        if not isinstance(data, dict):
            return
        number = data.get("编号")
        key = str(number if number not in (None, "") else len(self.result_records) + 1)
        self.result_records[key] = dict(data)
        values = (
            number,
            data.get("抓取状态", ""),
            data.get("题型", ""),
            self._preview_text(data.get("题目", ""), 180),
            self._preview_text(data.get("正确答案", ""), 80),
            self._preview_text(data.get("解析", ""), 120),
            str(len(data.get("_media") or [])) if data.get("_media") else ("有" if data.get("图片") else ""),
            self._preview_text(data.get("错误信息", ""), 120),
        )
        if self.preview_tree.exists(key):
            self.preview_tree.item(key, values=values)
        else:
            self.preview_tree.insert("", "end", iid=key, values=values)
        self.preview_tree.see(key)
        self._refresh_stats()

    def _refresh_stats(self):
        records = list(self.result_records.values())
        processed = len(records)
        success = sum(1 for r in records if r.get("抓取状态") == "成功")
        failed = sum(1 for r in records if r.get("抓取状态") == "失败")
        rate = (success / processed * 100) if processed else 0.0
        self.processed_var.set(str(processed))
        self.success_var.set(str(success))
        self.failed_var.set(str(failed))
        self.success_rate_var.set(f"{rate:.1f}%" if processed else "0%")

    def show_selected_result(self, _event=None):
        selected = self.preview_tree.selection()
        if not selected:
            return
        data = self.result_records.get(selected[0])
        if not data:
            return
        option_lines = []
        for key in sorted((k for k in data if str(k).startswith("选项")), key=str):
            option_lines.append(str(data.get(key, "")))
        body = [
            f"编号：{data.get('编号', '')}",
            f"状态：{data.get('抓取状态', '')}",
            f"题型：{data.get('题型', '')}",
            "",
            f"题目：\n{data.get('题目', '')}",
        ]
        if option_lines:
            body.extend(["", "选项：", *option_lines])
        body.extend(["", f"正确答案：{data.get('正确答案', '')}"])
        if data.get("解析"):
            body.extend(["", f"解析：\n{data.get('解析')}"])
        if data.get("公式"):
            body.extend(["", f"公式：\n{data.get('公式')}"])
        if data.get("图片"):
            body.extend(["", f"图片：\n{data.get('图片')}"])
        if data.get("错误信息"):
            body.extend(["", f"错误信息：{data.get('错误信息')}"])
        messagebox.showinfo("题目详情", "\n".join(body), parent=self.root)

    def _process_events(self):
        try:
            while True:
                kind, payload = self.event_queue.get_nowait()
                if kind == "log":
                    self.append_log(payload)
                elif kind == "env_result":
                    for_task, result = payload
                    self._handle_environment_result(bool(for_task), result or {})
                elif kind == "login_ready":
                    if self.running and not (self.stop_event and self.stop_event.is_set()):
                        target = int(payload or 1)
                        self.waiting_for_login = True
                        self.status_var.set("等待手动登录")
                        self.start_button.configure(text="登录完成，开始抓取", state="normal")
                        if target > 1:
                            self.append_log(f"🔐 请在 Chrome 中完成登录，并确认当前是第 {target} 题。")
                        else:
                            self.append_log("🔐 请在 Chrome 中完成登录，并进入第一道题。")
                elif kind == "progress":
                    current, planned = payload
                    self.progress.configure(maximum=max(1, planned), value=current)
                    self.progress_text_var.set(f"{current} / {planned}")
                    self.status_var.set(f"正在抓取第 {min(current + 1, planned)} 题…" if current < planned else "正在整理结果…")
                elif kind == "result":
                    self._handle_result(payload)
                elif kind == "summary":
                    self.run_summary = payload or {}
                    if self.run_summary:
                        self.append_log(
                            "📌 本次统计："
                            f"已处理 {self.run_summary.get('processed', 0)}，"
                            f"成功 {self.run_summary.get('success', 0)}，"
                            f"失败 {self.run_summary.get('failed', 0)}。"
                        )
                elif kind == "error":
                    self.had_error = True
                    message, details = payload
                    self.append_log(f"❌ 程序运行出错：{message}")
                    self.append_log(details)
                    self.notebook.select(1)
                    messagebox.showerror("运行出错", f"抓取过程中发生错误：\n\n{message}\n\n详细信息已写入运行日志。", parent=self.root)
                elif kind == "finished":
                    self._on_worker_finished()
        except queue.Empty:
            pass
        if self.root.winfo_exists():
            self.root.after(100, self._process_events)

    def _on_worker_finished(self):
        was_stopped = bool(self.stop_event and self.stop_event.is_set())
        self.running = False
        self.waiting_for_login = False
        self.scraper = None
        self.pending_task = None
        self.start_button.configure(text="重新开始", state="normal")
        self.stop_button.configure(state="disabled")
        self.env_button.configure(state="normal")
        self._set_inputs_enabled(True)

        summary_status = (self.run_summary or {}).get("status")
        if was_stopped or summary_status == "stopped":
            self.status_var.set("已停止，可断点续抓")
            self.append_log("⏹ 任务已停止，断点已保留；下次启动同一任务可继续。")
        elif self.had_error:
            self.status_var.set("运行失败，可尝试续抓")
            self.append_log("❌ 任务因致命错误结束；数据和断点会尽量保留，请查看日志。")
        elif summary_status == "interrupted":
            self.status_var.set("未完成，可断点续抓")
            reason = (self.run_summary or {}).get("reason", "")
            self.append_log(f"⚠️ 任务中途结束：{reason or '未能继续进入下一题'}")
            self.append_log("♻️ 下次运行相同网址和保存目录时，可选择断点续抓。")
        else:
            self.status_var.set("已完成")
            self.append_log("✅ 任务完整结束。可查看结果预览，或打开输出目录查看所选 Excel / Word / JSON 结果及 media 图片。")

        if self.current_log_file:
            self.append_log(f"🧾 本次日志文件：{self.current_log_file}")
            self.last_log_file = self.current_log_file
        if self.close_when_finished and self.root.winfo_exists():
            self.root.after(120, self.root.destroy)

    def on_close(self):
        if self.running:
            if not messagebox.askyesno(
                "退出程序",
                "抓取任务仍在运行。确定要退出吗？\n程序会先保存断点和已抓取数据，再关闭。",
                parent=self.root,
            ):
                return
            self.close_when_finished = True
            self.status_var.set("正在保存并退出…")
            self.start_button.configure(state="disabled")
            self.stop_button.configure(state="disabled")
            self.env_button.configure(state="disabled")
            self.append_log("⏳ 正在安全退出：先保存断点和当前结果…")
            if self.stop_event:
                self.stop_event.set()
            if self.login_event:
                self.login_event.set()
            if self.checking_environment and self.scraper is None:
                # 环境检测线程结束后 _handle_environment_result 会负责真正退出。
                return
            return
        self.root.destroy()


def main():
    root = tk.Tk()
    QuestionScraperGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()
