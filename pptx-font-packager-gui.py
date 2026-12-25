"""PPT Font Packager GUI."""
import os
import queue
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import pptx_font_core as core

try:
    import tkinterdnd2
except Exception:
    tkinterdnd2 = None

ROOT = (Path(sys.executable).resolve().parent if getattr(sys, "frozen", False)
        else Path(__file__).resolve().parent)
LOGFILE = ROOT / "packager.log"
BG = "#f5f7fb"
CARD = "#ffffff"
INK = "#172033"
MUTED = "#64748b"
BLUE = "#2878e5"
GREEN = "#16834d"
RED = "#c43c48"
AMBER = "#ae6b16"
LINE = "#e4e9f1"


def log(message):
    try:
        with open(LOGFILE, "a", encoding="utf-8") as stream:
            stream.write(f"[font-packager] {message}\n")
    except OSError:
        pass


def page_label(pages):
    if not pages:
        return "—"
    values = []
    start = previous = pages[0]
    for page in pages[1:]:
        if page == previous + 1:
            previous = page
        else:
            values.append(str(start) if start == previous else f"{start}–{previous}")
            start = previous = page
    values.append(str(start) if start == previous else f"{start}–{previous}")
    return "P. " + ", ".join(values)


class FontPackagerGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("PPT 字体打包工具")
        self.root.geometry("980x730")
        self.root.minsize(820, 600)
        self.root.configure(bg=BG)
        self.root.protocol("WM_DELETE_WINDOW", self._close)
        self.pptx_path = None
        self.local_index = {}
        self.font_rows = []
        self.queue = queue.Queue()
        self.busy = False
        self.closed = False
        self.scan_done = False
        self.active_downloads = set()
        self._style()
        self._build()
        self._enable_drop()
        self._set_status("正在读取本机字体库…")
        self._run_async(self._load_font_index, self._font_index_done)
        self.root.after(80, self._drain_queue)

    def _style(self):
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("TButton", font=("Microsoft YaHei UI", 10), padding=(11, 7),
                        foreground=INK, background=CARD, bordercolor=LINE)
        style.map("TButton", background=[("active", "#eef4ff"), ("disabled", "#f0f2f5")])
        style.configure("Primary.TButton", font=("Microsoft YaHei UI", 10, "bold"),
                        padding=(15, 8), foreground="#ffffff", background=BLUE)
        style.map("Primary.TButton", background=[("active", "#1d5ebd"), ("disabled", "#a9c5ed")],
                  foreground=[("disabled", "#eff6ff")])
        style.configure("Small.TButton", font=("Microsoft YaHei UI", 9), padding=(7, 4),
                        foreground=BLUE, background="#edf5ff")
        style.map("Small.TButton", background=[("active", "#dceaff")])
        style.configure("TScrollbar", background="#d5deea", troughcolor="#f0f3f7",
                        arrowcolor="#718096")

    def _text(self, parent, text="", size=10, color=INK, bold=False, bg=CARD, **kwargs):
        return tk.Label(parent, text=text, font=("Microsoft YaHei UI", size, "bold" if bold else "normal"),
                        fg=color, bg=bg, **kwargs)

    def _build(self):
        outer = tk.Frame(self.root, bg=BG)
        outer.pack(fill="both", expand=True, padx=25, pady=20)

        header = tk.Frame(outer, bg=BG)
        header.pack(fill="x", pady=(0, 16))
        title_box = tk.Frame(header, bg=BG)
        title_box.pack(side="left")
        self._text(title_box, "PPT 字体打包", size=22, bold=True, bg=BG).pack(anchor="w")
        self._text(title_box, "找出缺失字体，核对本机字体库，生成可交付的安装包",
                   size=10, color=MUTED, bg=BG).pack(anchor="w", pady=(4, 0))
        self.badge = self._text(header, "字体库读取中", size=9, color=BLUE,
                                bg="#eaf3ff", padx=11, pady=6)
        self.badge.pack(side="right", anchor="n", pady=4)

        drop_card = tk.Frame(outer, bg=CARD, highlightbackground=LINE, highlightthickness=1)
        drop_card.pack(fill="x", pady=(0, 12))
        self.drop = tk.Frame(drop_card, bg=CARD, height=90)
        self.drop.pack(fill="x", padx=1, pady=1)
        self.drop.pack_propagate(False)
        self.drop_label = self._text(self.drop, "将 .pptx 文件拖到这里，或点击选择",
                                     size=11, color=BLUE, bold=True, cursor="hand2")
        self.drop_label.pack(expand=True)
        self.drop_subtitle = self._text(
            self.drop, "选择后不会自动扫描，请点击「开始扫描」确认执行",
            size=9, color=MUTED, cursor="hand2")
        self.drop_subtitle.pack(pady=(0, 14))
        for widget in (drop_card, self.drop, self.drop_label, self.drop_subtitle):
            widget.bind("<Button-1>", lambda _event: self._pick_file())

        action = tk.Frame(outer, bg=BG)
        action.pack(fill="x", pady=(0, 12))
        file_info = tk.Frame(action, bg=BG)
        file_info.pack(side="left", fill="x", expand=True, padx=(2, 12))
        self.file_var = tk.StringVar(value="尚未选择 PPTX")
        self.path_var = tk.StringVar(value="可以拖拽，也可以点击上方区域选择文件")
        self._text(file_info, text="", size=10, bg=BG, anchor="w",
                   textvariable=self.file_var).pack(fill="x")
        self._text(file_info, text="", size=9, color=MUTED, bg=BG, anchor="w",
                   textvariable=self.path_var).pack(fill="x", pady=(3, 0))
        ttk.Button(action, text="选择文件…", command=self._pick_file).pack(side="right", padx=(7, 0))
        self.scan_button = ttk.Button(action, text="▶  开始扫描", style="Primary.TButton",
                                      command=self._scan)
        self.scan_button.pack(side="right")
        self.scan_button.configure(state="disabled")

        panel = tk.Frame(outer, bg=CARD, highlightbackground=LINE, highlightthickness=1)
        panel.pack(fill="both", expand=True)
        top = tk.Frame(panel, bg=CARD)
        top.pack(fill="x", padx=15, pady=(13, 8))
        self.summary_var = tk.StringVar(value="等待扫描")
        self._text(top, text="", size=11, bold=True, textvariable=self.summary_var).pack(side="left")
        self._text(top, "本机有   ·   缺失   ·   出现页码", size=9, color=MUTED).pack(side="right")

        headings = tk.Frame(panel, bg="#f4f6f9")
        headings.pack(fill="x", padx=12)
        widths = ((0, 44, 190), (1, 9, 58), (2, 11, 72), (3, 20, 120), (4, 16, 110))
        for column, weight, minimum in widths:
            headings.grid_columnconfigure(column, weight=weight, minsize=minimum)
        for column, text in enumerate(("字体名称", "使用次数", "本机状态", "出现页码", "操作")):
            self._text(headings, text, size=9, color=MUTED, bg="#f4f6f9",
                       anchor="w" if column in (0, 3, 4) else "center").grid(
                row=0, column=column, sticky="ew", padx=(10 if column == 0 else 4, 5), pady=9)

        body = tk.Frame(panel, bg=CARD)
        self.list_body = body
        body.pack(fill="both", expand=True, padx=12, pady=(0, 1))
        self.canvas = tk.Canvas(body, bg=CARD, highlightthickness=0, borderwidth=0)
        scrollbar = ttk.Scrollbar(body, orient="vertical", command=self.canvas.yview)
        self.vbar = scrollbar
        self.canvas.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)
        self.rows = tk.Frame(self.canvas, bg=CARD)
        self.window_id = self.canvas.create_window((0, 0), window=self.rows, anchor="nw")
        self.rows.bind("<Configure>", lambda _event: self._refresh_scroll())
        self.canvas.bind("<Configure>", self._canvas_resize)
        # A bind on the canvas misses the ttk scrollbar and child row widgets.
        # A scoped bind_all sees wheel events from every widget in this list.
        self.root.bind_all("<MouseWheel>", self._wheel, add="+")
        self.canvas.bind("<KeyPress-Up>", lambda _event: self.canvas.yview_scroll(-1, "units"))
        self.canvas.bind("<KeyPress-Down>", lambda _event: self.canvas.yview_scroll(1, "units"))
        self.canvas.bind("<Prior>", lambda _event: self.canvas.yview_scroll(-1, "pages"))
        self.canvas.bind("<Next>", lambda _event: self.canvas.yview_scroll(1, "pages"))
        self.canvas.bind("<Home>", lambda _event: self.canvas.yview_moveto(0))
        self.canvas.bind("<End>", lambda _event: self.canvas.yview_moveto(1))

        footer = tk.Frame(outer, bg=BG)
        footer.pack(fill="x", pady=(12, 0))
        status = tk.Frame(footer, bg=BG)
        status.pack(side="left", fill="x", expand=True, padx=(2, 13))
        self.status_var = tk.StringVar(value="就绪")
        self._text(status, text="", size=9, color=MUTED, bg=BG, anchor="w",
                   textvariable=self.status_var).pack(fill="x", pady=(0, 4))
        self.progress = ttk.Progressbar(status, mode="indeterminate")
        self.progress.pack(fill="x")
        self.pack_button = ttk.Button(footer, text="📦  打包已匹配字体",
                                      style="Primary.TButton", command=self._pack)
        self.pack_button.pack(side="right")
        self.pack_button.configure(state="disabled")
        self._empty("先选择 PPTX，再点击「开始扫描」。")

    def _enable_drop(self):
        if tkinterdnd2 is None or not hasattr(self.root, "drop_target_register"):
            self._set_status("拖拽组件不可用，可点击「选择文件…」。")
            return
        try:
            self.drop.drop_target_register(tkinterdnd2.DND_FILES)
            self.drop.dnd_bind("<<Drop>>", self._drop_event)
            self.drop.dnd_bind("<<DropEnter>>", lambda _event: self._drop_highlight(True))
            self.drop.dnd_bind("<<DropLeave>>", lambda _event: self._drop_highlight(False))
        except Exception as error:
            log(f"拖拽初始化失败：{error}")
            self._set_status("拖拽不可用，可点击「选择文件…」。")

    def _drop_highlight(self, enabled):
        color = "#eef5ff" if enabled else CARD
        self.drop.configure(bg=color)
        self.drop_label.configure(bg=color, text="松开鼠标以选择 PPTX" if enabled else self._drop_title())
        self.drop_subtitle.configure(bg=color)

    def _drop_title(self):
        return "拖入其他 .pptx 以切换文件" if self.pptx_path else "将 .pptx 文件拖到这里，或点击选择"

    def _drop_event(self, event):
        try:
            values = self.root.tk.splitlist(getattr(event, "data", ""))
        except tk.TclError:
            values = [getattr(event, "data", "")]
        path = next((str(value).strip("{}") for value in values
                     if str(value).lower().endswith(".pptx")), "")
        self._drop_highlight(False)
        if path:
            self._select_file(path)
        else:
            messagebox.showwarning("格式不支持", "请拖入标准 .pptx 文件。旧版 .ppt 需要先另存为 .pptx。",
                                   parent=self.root)
        return "copy"

    def _pick_file(self):
        path = filedialog.askopenfilename(
            title="选择 PowerPoint 演示文稿",
            filetypes=[("PowerPoint 演示文稿", "*.pptx"), ("所有文件", "*.*")])
        if path:
            self._select_file(path)

    def _select_file(self, path):
        candidate = Path(path)
        if candidate.suffix.casefold() != ".pptx":
            messagebox.showwarning("格式不支持", "请将旧版演示文稿另存为 .pptx 后再选择。",
                                   parent=self.root)
            return
        self.pptx_path = str(candidate.resolve())
        self.scan_done = False
        self.font_rows = []
        self.file_var.set(candidate.name)
        self.path_var.set(str(candidate.parent))
        self.drop_label.configure(text=self._drop_title())
        self.summary_var.set("等待扫描")
        self.scan_button.configure(state="normal")
        self.pack_button.configure(state="disabled")
        self._empty("文件已就绪。点击「开始扫描」后读取字体清单。")
        self._set_status("文件已选择，尚未开始扫描。")

    def _scan(self):
        if self.busy or not self.pptx_path:
            return
        if not Path(self.pptx_path).is_file():
            messagebox.showerror("文件不存在", "原始 PPTX 已不存在，请重新选择文件。", parent=self.root)
            return
        self.busy = True
        self.scan_done = False
        self.font_rows = []
        self.scan_button.configure(state="disabled")
        self.pack_button.configure(state="disabled")
        self._empty("正在读取字体和出现页码…")
        self._start_progress("正在扫描本机字体库…")
        self._run_async(self._scan_worker, self._scan_done)

    def _scan_worker(self):
        download_dir = Path(self.pptx_path).parent / (Path(self.pptx_path).stem + "_下载字体")
        self.local_index = core.find_local_fonts(self._font_dirs(download_dir), logger=log)
        usage = core.extract_font_usage(self.pptx_path)
        rows = []
        for name, details in usage.items():
            found = core.match_local_font(name, self.local_index) is not None
            rows.append({"name": name, "count": details["count"], "pages": details["pages"],
                         "has_local": found, "status": "本机有" if found else "缺失",
                         "buttons": [] if found else [("搜索字体", "download")], "hint": ""})
        rows.sort(key=lambda item: (item["has_local"], -item["count"], item["name"].casefold()))
        return rows

    def _scan_done(self, rows, error):
        self.busy = False
        self._stop_progress()
        self.scan_button.configure(state="normal")
        if error:
            log(f"扫描失败：{error}")
            self._empty("读取失败，请选择有效、未损坏且未加密的 .pptx。")
            self._set_status(f"扫描失败：{error}")
            messagebox.showerror("读取 PPT 失败", str(error), parent=self.root)
            return
        self.font_rows = rows or []
        self.scan_done = True
        if not self.font_rows:
            self.summary_var.set("未发现字体设置")
            self._empty("未发现显式字体设置。文档可能只使用主题继承，或没有文字。")
            self._set_status("扫描完成，未发现可读取的字体设置。")
            return
        missing = sum(not item["has_local"] for item in self.font_rows)
        self.summary_var.set(f"{len(self.font_rows)} 种字体  ·  本机有 {len(self.font_rows)-missing}  ·  缺失 {missing}")
        self._render_rows()
        self.pack_button.configure(state="normal")
        self._set_status("扫描完成。打包时会收集匹配到的全部字体变体。")

    def _font_dirs(self, download_dir=None):
        roots = [Path(os.environ.get("SYSTEMROOT", "C:\\Windows")) / "Fonts",
                 Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft" / "Windows" / "Fonts"]
        if download_dir and Path(download_dir).exists():
            roots.append(Path(download_dir))
        return roots

    def _load_font_index(self):
        return core.find_local_fonts(self._font_dirs(), logger=log)

    def _font_index_done(self, result, error):
        if error:
            self.badge.configure(text="字体库读取失败", fg=AMBER, bg="#fff4dd")
            self._set_status("本机字体库读取失败，扫描时会重试。")
            return
        self.local_index = result or {}
        total = sum(len(value) for value in self.local_index.values())
        self.badge.configure(text=f"本机字体 · {total:,} 个文件", fg=GREEN, bg="#e8f6ee")
        self._set_status(f"本机字体库就绪，共 {total:,} 个文件。")

    def _empty(self, message):
        for child in self.rows.winfo_children():
            child.destroy()
        self._text(self.rows, message, size=10, color=MUTED, bg=CARD,
                   anchor="w", justify="left", wraplength=760).pack(fill="x", padx=17, pady=22)
        self.canvas.yview_moveto(0)
        self._refresh_scroll()

    def _render_rows(self):
        for child in self.rows.winfo_children():
            child.destroy()
        for index, row in enumerate(self.font_rows):
            bg = CARD if index % 2 == 0 else "#fafbfd"
            item = tk.Frame(self.rows, bg=bg)
            item.pack(fill="x")
            for column, weight, minimum in ((0, 44, 190), (1, 9, 58), (2, 11, 72), (3, 20, 120), (4, 16, 110)):
                item.grid_columnconfigure(column, weight=weight, minsize=minimum)
            self._text(item, row["name"], size=9, bg=bg, anchor="w", justify="left",
                       wraplength=450).grid(row=0, column=0, sticky="ew", padx=(10, 5), pady=(10, 2))
            self._text(item, str(row["count"]), size=9, color=MUTED, bg=bg).grid(
                row=0, column=1, sticky="ew", padx=3, pady=(10, 2))
            good = row["has_local"]
            self._text(item, row["status"], size=9, color=GREEN if good else RED,
                       bg="#eaf7ef" if good else "#fff0f0", padx=6, pady=3).grid(
                row=0, column=2, sticky="w", padx=4, pady=(9, 2))
            self._text(item, page_label(row["pages"]), size=9, color=MUTED, bg=bg,
                       anchor="w").grid(row=0, column=3, sticky="ew", padx=6, pady=(10, 2))
            buttons = tk.Frame(item, bg=bg)
            buttons.grid(row=0, column=4, sticky="w", padx=5, pady=(5, 2))
            for label, action in row.get("buttons", []):
                ttk.Button(buttons, text=label, style="Small.TButton",
                           command=lambda name=row["name"], kind=action:
                           self._row_action(name, kind)).pack(side="left", padx=(0, 4))
            if row.get("hint"):
                self._text(item, row["hint"], size=8, color=MUTED, bg=bg,
                           anchor="w", justify="left", wraplength=760).grid(
                    row=1, column=0, columnspan=5, sticky="ew", padx=10, pady=(0, 7))
            else:
                item.grid_rowconfigure(1, minsize=4)
            tk.Frame(self.rows, bg=LINE, height=1).pack(fill="x")
        self.canvas.yview_moveto(0)
        self._refresh_scroll()

    def _refresh_scroll(self):
        try:
            self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        except tk.TclError:
            pass

    def _canvas_resize(self, event):
        self.canvas.itemconfigure(self.window_id, width=event.width)
        self._refresh_scroll()

    def _bind_wheel(self, widget):
        widget.bind("<MouseWheel>", self._wheel)

    def _wheel(self, event):
        target = getattr(event, "widget", None)
        while target is not None and target is not self.list_body:
            target = getattr(target, "master", None)
        if target is None:
            return None
        delta = int(getattr(event, "delta", 0) or 0)
        if delta:
            self.canvas.yview_scroll(-3 if delta > 0 else 3, "units")
        return "break"

    def _row_action(self, name, action):
        if action == "open":
            row = next((item for item in self.font_rows if item["name"] == name), None)
            if row and row.get("link"):
                try:
                    os.startfile(row["link"])
                except OSError:
                    pass
            return
        if action != "download" or name in self.active_downloads:
            return
        row = next((item for item in self.font_rows if item["name"] == name), None)
        if not row:
            return
        self.active_downloads.add(name)
        row["status"] = "搜索中"
        row["buttons"] = []
        row["hint"] = "正在搜索来源并校验下载内容…"
        self._render_rows()
        self._start_progress(f"正在搜索「{name}」…")
        self._run_async(lambda: self._download_worker(name),
                        lambda result, error: self._download_done(name, result, error))

    def _download_worker(self, name):
        result = core.search_font_download(name, logger=log)
        if result.get("direct"):
            folder = Path(self.pptx_path).parent / (Path(self.pptx_path).stem + "_下载字体")
            files = core.download_font_file(result["direct"], folder, logger=log)
            result["downloaded_files"] = files
            if files:
                result["match"] = core.match_local_font(name, core.find_local_fonts([folder], logger=log))
        return result

    def _download_done(self, name, result, error):
        self.active_downloads.discard(name)
        self._stop_progress()
        row = next((item for item in self.font_rows if item["name"] == name), None)
        if not row:
            return
        if error:
            row["status"] = "缺失"
            row["buttons"] = [("重试搜索", "download")]
            row["hint"] = f"搜索失败：{error}"
        elif not result or not result.get("found"):
            row["status"] = "缺失"
            row["buttons"] = [("重试搜索", "download")]
            row["hint"] = "没有找到可靠结果，可核对 PPT 中的完整字体名称后重试。"
        elif result.get("direct") and result.get("match"):
            folder = Path(self.pptx_path).parent / (Path(self.pptx_path).stem + "_下载字体")
            self.local_index = core.find_local_fonts(self._font_dirs(folder), logger=log)
            row["has_local"] = True
            row["status"] = "已验证"
            row["buttons"] = []
            files = result.get("downloaded_files", [])
            row["hint"] = "已下载并验证：" + "、".join(Path(path).name for path in files[:3])
            if len(files) > 3:
                row["hint"] += f" 等 {len(files)} 个文件"
            self._set_status(f"已验证「{name}」，可继续打包。")
        elif result.get("direct"):
            row["status"] = "仍缺失"
            row["buttons"] = [("重新搜索", "download")]
            row["hint"] = "下载内容没有匹配到该字体族名，因此不会标成已找到。"
        else:
            link = result.get("link") or result.get("page", "")
            row["status"] = "待查看"
            row["buttons"] = [("打开来源", "open")]
            row["link"] = link
            row["hint"] = f"{result.get('site', '字体站')}：{result.get('note', '请检查授权和下载方式')}"
            if result.get("code"):
                row["hint"] += f"；提取码：{result['code']}"
            if link:
                try:
                    os.startfile(link)
                except OSError:
                    pass
            self._set_status(f"已找到「{name}」的来源页面。")
        self._render_rows()

    def _pack(self):
        if self.busy or not self.scan_done or not self.pptx_path:
            return
        self.busy = True
        self.scan_button.configure(state="disabled")
        self.pack_button.configure(state="disabled")
        self._start_progress("正在创建字体包…")
        self._run_async(self._pack_worker, self._pack_done)

    def _pack_worker(self):
        output = Path(self.pptx_path).parent / (Path(self.pptx_path).stem + "_fonts")
        usage = {row["name"]: {"count": row["count"], "pages": row["pages"]}
                 for row in self.font_rows}
        def report_progress(number, total, name):
            self.queue.put(("status", f"正在打包 {number}/{total} · {name}"))
        return core.build_package(self.pptx_path, usage, self.local_index, output,
                                  logger=log, progress=report_progress)

    def _pack_done(self, result, error):
        self.busy = False
        self._stop_progress()
        self.scan_button.configure(state="normal")
        self.pack_button.configure(state="normal" if self.scan_done else "disabled")
        if error:
            log(f"打包失败：{error}")
            self._set_status(f"打包失败：{error}")
            messagebox.showerror("打包失败", str(error), parent=self.root)
            return
        report = result["report"]
        missing = len(report["not_found"])
        matched = len(report["from_local"])
        self.summary_var.set(f"打包完成  ·  匹配 {matched}  ·  缺失 {missing}")
        self._set_status(f"已保存：{result['zip']}")
        detail = f"压缩包：\n{result['zip']}\n\n报告：\n{result['report_path']}\n\n"
        detail += f"本机匹配 {matched} 种，仍缺失 {missing} 种。"
        if missing:
            detail += "\n\n缺失字体及出现页码：\n" + "\n".join(
                f"• {item['name']}（{page_label(item['pages'])}）" for item in report["not_found"][:16])
        detail += "\n\n发送字体文件前，请检查每种字体的再分发许可证。"
        messagebox.showinfo("字体包已生成", detail, parent=self.root)

    def _run_async(self, worker, callback):
        def run():
            try:
                result = worker()
                self.queue.put(("done", callback, result, None))
            except Exception as error:
                log(f"后台任务失败：{error}")
                self.queue.put(("done", callback, None, error))
        threading.Thread(target=run, daemon=True).start()

    def _drain_queue(self):
        if self.closed:
            return
        try:
            while True:
                task = self.queue.get_nowait()
                if task[0] == "done":
                    _, callback, result, error = task
                    callback(result, error)
                else:
                    self._set_status(task[1])
        except queue.Empty:
            pass
        self.root.after(80, self._drain_queue)

    def _start_progress(self, message):
        self.progress.start(10)
        self._set_status(message)

    def _stop_progress(self):
        self.progress.stop()

    def _set_status(self, message):
        if not self.closed:
            self.status_var.set(message)

    def _close(self):
        self.closed = True
        self.root.destroy()


def main():
    try:
        app = tkinterdnd2.Tk() if tkinterdnd2 is not None else tk.Tk()
    except Exception:
        app = tk.Tk()
    FontPackagerGUI(app)
    app.mainloop()


if __name__ == "__main__":
    main()
