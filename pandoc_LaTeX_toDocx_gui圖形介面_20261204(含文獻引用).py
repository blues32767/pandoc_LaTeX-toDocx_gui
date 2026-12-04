"""
LaTeX → Word 批次轉換工具（2026 介面版）
- 以 Pandoc + citeproc 轉換 .tex，保留 \\cite{} 文獻引用並輸出參考文獻清單
- 自動讀取 .tex 內的 \\bibliography{} / \\addbibresource{}，找不到時使用同資料夾的 references.bib
- 可手動指定 .bib、CSL 引用樣式（如 APA）與 Word 樣式範本

需求：Pandoc 2.11 以上、Python 3.9 以上；拖曳功能需 pip install tkinterdnd2（選用）
"""

import os
import queue
import re
import shutil
import subprocess
import threading
import time
import webbrowser
import zipfile
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    DND_AVAILABLE = True
except ImportError:  # 未安裝 tkinterdnd2 時仍可用按鈕選檔
    DND_FILES = None
    TkinterDnD = None
    DND_AVAILABLE = False


APP_TITLE = "LaTeX → Word 轉換工具"
PANDOC_URL = "https://github.com/jgm/pandoc/releases"
CSL_URL = "https://www.zotero.org/styles"
REF_TITLE_ZH = "參考文獻"
REF_TITLE_DEFAULT = "References"
CREATE_NO_WINDOW = 0x08000000 if os.name == "nt" else 0

# ---------- 2026 設計系統：Calm Neutral + 單一強調色 ----------
C = {
    "canvas": "#F3F4F6",
    "surface": "#FFFFFF",
    "inset": "#F9FAFB",
    "line": "#E5E7EB",
    "ink": "#111827",
    "ink_soft": "#4B5563",
    "ink_mute": "#9CA3AF",
    "accent": "#4F46E5",
    "accent_hi": "#4338CA",
    "accent_soft": "#EEF2FF",
    "ok": "#059669",
    "ok_soft": "#ECFDF5",
    "warn": "#B45309",
    "warn_soft": "#FFFBEB",
    "err": "#DC2626",
    "err_soft": "#FEF2F2",
    "term_bg": "#0B1220",
    "term_fg": "#D1D5DB",
    "term_dim": "#6B7280",
    "term_ok": "#34D399",
    "term_warn": "#FBBF24",
    "term_err": "#F87171",
    "term_info": "#93C5FD",
}
FONT = "Microsoft JhengHei UI"
F = {
    "h1": (FONT, 20, "bold"),
    "h2": (FONT, 11, "bold"),
    "body": (FONT, 10),
    "small": (FONT, 9),
    "tag": ("Consolas", 8, "bold"),
    "mono": ("Consolas", 9),
}

# ---------- 純邏輯：LaTeX 文獻偵測與 Pandoc 指令組合 ----------
CITE_RE = re.compile(r"\\cite[a-zA-Z*]*\s*(?:\[[^\]]*\]\s*)*\{[^}]+\}")
BIB_CMD_RE = re.compile(r"\\(?:bibliography|addbibresource)\s*(?:\[[^\]]*\])?\s*\{([^}]+)\}")
COMMENT_RE = re.compile(r"(?m)(?<!\\)%.*$")


def read_tex(tex_path):
    """讀取 .tex 內容並移除註解（未跳脫的 %），避免註解中的指令被誤判。"""
    try:
        with open(tex_path, "r", encoding="utf-8", errors="replace") as f:
            return COMMENT_RE.sub("", f.read())
    except OSError:
        return ""


def detect_bib_files(tex_path):
    """依 \\bibliography{} 指令找出 .bib；找不到時回退使用同資料夾的 references.bib。"""
    tex_dir = os.path.dirname(tex_path)
    found = []
    for match in BIB_CMD_RE.finditer(read_tex(tex_path)):
        for name in match.group(1).split(","):
            name = name.strip()
            if not name:
                continue
            if not name.lower().endswith(".bib"):
                name += ".bib"
            candidate = os.path.normpath(os.path.join(tex_dir, name))
            if os.path.isfile(candidate) and candidate not in found:
                found.append(candidate)
    if not found:
        fallback = os.path.normpath(os.path.join(tex_dir, "references.bib"))
        if os.path.isfile(fallback):
            found.append(fallback)
    return found


def has_citations(tex_path):
    return bool(CITE_RE.search(read_tex(tex_path)))


def build_pandoc_command(tex_path, docx_path, bib_files=(), csl_path="", template_path="", ref_title=""):
    """組合 pandoc 指令。有 .bib 時才啟用 --citeproc，讓 \\cite{} 轉為 Word 文獻引用。"""
    tex_dir = os.path.dirname(tex_path)
    cmd = [
        "pandoc", tex_path,
        "-f", "latex", "-t", "docx",
        "-o", docx_path,
        f"--resource-path={tex_dir}{os.pathsep}.",
    ]
    if bib_files:
        cmd.append("--citeproc")
        cmd.extend(f"--bibliography={bib}" for bib in bib_files)
        if csl_path:
            cmd.append(f"--csl={csl_path}")
        if ref_title:
            cmd.append(f"--metadata=reference-section-title:{ref_title}")
    if template_path:
        cmd.append(f"--reference-doc={template_path}")
    return cmd


def docx_has_bibliography(docx_path, title):
    """驗證輸出的 Word 內是否含參考文獻區段標題。"""
    try:
        with zipfile.ZipFile(docx_path) as z:
            xml = z.read("word/document.xml").decode("utf-8", errors="ignore")
    except (OSError, KeyError, zipfile.BadZipFile):
        return False
    return title in xml


def get_pandoc_version():
    if not shutil.which("pandoc"):
        return None
    try:
        out = subprocess.run(
            ["pandoc", "--version"], capture_output=True, text=True,
            encoding="utf-8", errors="replace", creationflags=CREATE_NO_WINDOW,
        )
        first = out.stdout.splitlines()[0].strip() if out.stdout else ""
        return first or None
    except Exception:
        return None


def pandoc_major_minor(version_line):
    m = re.search(r"(\d+)\.(\d+)", version_line or "")
    return (int(m.group(1)), int(m.group(2))) if m else None


# ---------- GUI ----------
class ConverterApp:
    def __init__(self, root):
        self.root = root
        self.events = queue.Queue()
        self.files = []
        self.busy = False

        self.output_dir = tk.StringVar()
        self.template_path = tk.StringVar()
        self.csl_path = tk.StringVar()
        self.bib_manual = []
        self.bib_text = tk.StringVar(value=self._bib_auto_text())
        self.ref_title_on = tk.BooleanVar(value=True)
        self.count_text = tk.StringVar(value="尚未載入檔案")

        self.pandoc_version = get_pandoc_version()

        self._setup_window()
        self._build_layout()
        self._bind_drop()
        self._refresh_pandoc_pill()
        self.log("程式已啟動。拖曳 .tex 至視窗，或點擊「選擇 .tex」開始。", "info")
        if not DND_AVAILABLE:
            self.log("未安裝 tkinterdnd2，拖曳功能停用（可執行 pip install tkinterdnd2）。", "dim")
        ver = pandoc_major_minor(self.pandoc_version)
        if self.pandoc_version and ver and ver < (2, 11):
            self.log("Pandoc 版本過舊，請升級至 2.11 以上以支援 citeproc。", "warn")
        self.root.after(80, self._poll_events)

    # --- 視窗與樣式 ---
    def _setup_window(self):
        self.root.title(APP_TITLE)
        self.root.geometry("1060x820")
        self.root.minsize(980, 760)
        self.root.configure(bg=C["canvas"])
        self.style = ttk.Style(self.root)
        self.style.theme_use("clam")
        self.style.configure(
            "Mod.Treeview", background=C["surface"], fieldbackground=C["surface"],
            foreground=C["ink"], rowheight=30, font=F["body"], borderwidth=0,
        )
        self.style.configure(
            "Mod.Treeview.Heading", background=C["inset"], foreground=C["ink_soft"],
            font=F["small"], relief="flat", borderwidth=0, padding=(8, 6),
        )
        self.style.map(
            "Mod.Treeview",
            background=[("selected", C["accent_soft"])],
            foreground=[("selected", C["ink"])],
        )
        self.style.map("Mod.Treeview.Heading", background=[("active", C["line"])])
        self.style.configure(
            "Accent.Horizontal.TProgressbar", troughcolor=C["line"], background=C["accent"],
            bordercolor=C["line"], lightcolor=C["accent"], darkcolor=C["accent"], thickness=6,
        )
        self.style.configure("Vertical.TScrollbar", background=C["line"], troughcolor=C["surface"],
                             bordercolor=C["surface"], arrowcolor=C["ink_mute"])

    # --- 元件工廠 ---
    def _card(self, parent, step, title):
        outer = tk.Frame(parent, bg=C["surface"], highlightbackground=C["line"], highlightthickness=1)
        head = tk.Frame(outer, bg=C["surface"])
        head.pack(fill="x", padx=20, pady=(16, 10))
        tk.Label(head, text=step, font=F["tag"], fg=C["accent"], bg=C["surface"]).pack(anchor="w")
        tk.Label(head, text=title, font=F["h2"], fg=C["ink"], bg=C["surface"]).pack(anchor="w")
        body = tk.Frame(outer, bg=C["surface"])
        body.pack(fill="both", expand=True, padx=20, pady=(0, 18))
        return outer, body

    def _button(self, parent, text, command, primary=False):
        if primary:
            bg, fg, hover, border = C["accent"], "#FFFFFF", C["accent_hi"], C["accent"]
        else:
            bg, fg, hover, border = C["inset"], C["ink"], C["line"], C["line"]
        return tk.Button(
            parent, text=text, command=command, bg=bg, fg=fg,
            activebackground=hover, activeforeground=fg, relief="flat", bd=0,
            highlightthickness=1, highlightbackground=border, highlightcolor=border,
            padx=14, pady=7, font=F["body"], cursor="hand2",
        )

    def _link(self, parent, text, command, bg, fg=None, font=None):
        lbl = tk.Label(parent, text=text, bg=bg, fg=fg or C["accent"], cursor="hand2",
                       font=font or F["small"])
        lbl.bind("<Button-1>", lambda e: command())
        return lbl

    def _field(self, parent, row, label, var, command, btn_text, hint="", extra=None):
        tk.Label(parent, text=label, font=F["body"], fg=C["ink"], bg=C["surface"]).grid(
            row=row, column=0, columnspan=2, sticky="w", pady=(12, 0))
        entry = tk.Entry(
            parent, textvariable=var, state="readonly", readonlybackground=C["inset"],
            fg=C["ink"], relief="flat", highlightthickness=1, highlightbackground=C["line"],
            highlightcolor=C["accent"], font=F["small"],
        )
        entry.grid(row=row + 1, column=0, sticky="ew", pady=(5, 0), ipady=5)
        self._button(parent, btn_text, command).grid(row=row + 1, column=1, padx=(8, 0), pady=(5, 0))
        next_row = row + 2
        if hint:
            tk.Label(parent, text=hint, font=F["small"], fg=C["ink_mute"], bg=C["surface"],
                     wraplength=380, justify="left").grid(row=next_row, column=0, columnspan=2,
                                                          sticky="w", pady=(4, 0))
            next_row += 1
        if extra:
            extra_widget = extra(parent)
            extra_widget.grid(row=next_row, column=0, columnspan=2, sticky="w", pady=(2, 0))
            next_row += 1
        return next_row

    # --- 版面 ---
    def _build_layout(self):
        # Header
        header = tk.Frame(self.root, bg=C["canvas"])
        header.pack(fill="x", padx=28, pady=(22, 10))
        title_box = tk.Frame(header, bg=C["canvas"])
        title_box.pack(side="left")
        tk.Label(title_box, text="LaTeX → Word", font=F["h1"], fg=C["ink"], bg=C["canvas"]).pack(anchor="w")
        tk.Label(title_box, text="Pandoc 批次轉換 · 保留 BibTeX 文獻引用與參考文獻清單",
                 font=F["small"], fg=C["ink_soft"], bg=C["canvas"]).pack(anchor="w", pady=(2, 0))
        self.pill = tk.Label(header, font=F["small"], padx=14, pady=7, cursor="arrow")
        self.pill.pack(side="right", anchor="e")

        # Body grid
        body = tk.Frame(self.root, bg=C["canvas"])
        body.pack(fill="both", expand=True, padx=28, pady=(4, 0))
        body.columnconfigure(0, weight=3, uniform="col")
        body.columnconfigure(1, weight=2, uniform="col")
        body.rowconfigure(0, weight=1)
        body.rowconfigure(2, weight=1)

        self._build_files_card(body)
        self._build_settings_card(body)
        self._build_action_bar(body)
        self._build_log_card(body)

    def _build_files_card(self, parent):
        card, inner = self._card(parent, "STEP 01", "選擇 LaTeX 檔案")
        card.grid(row=0, column=0, sticky="nsew", padx=(0, 8), pady=(0, 8))

        toolbar = tk.Frame(inner, bg=C["surface"])
        toolbar.pack(fill="x")
        self._button(toolbar, "＋ 選擇 .tex", self.select_files, primary=True).pack(side="left")
        self._button(toolbar, "移除選取", self.remove_selected).pack(side="left", padx=(8, 0))
        self._button(toolbar, "清空", self.clear_files).pack(side="left", padx=(8, 0))
        tk.Label(toolbar, textvariable=self.count_text, font=F["small"], fg=C["ink_soft"],
                 bg=C["surface"]).pack(side="right")

        tree_wrap = tk.Frame(inner, bg=C["surface"])
        tree_wrap.pack(fill="both", expand=True, pady=(14, 0))
        self.tree = ttk.Treeview(
            tree_wrap, columns=("name", "status", "dir"), show="headings",
            style="Mod.Treeview", selectmode="extended",
        )
        self.tree.heading("name", text="檔名")
        self.tree.heading("status", text="狀態")
        self.tree.heading("dir", text="所在資料夾")
        self.tree.column("name", width=190, anchor="w")
        self.tree.column("status", width=80, anchor="center", stretch=False)
        self.tree.column("dir", width=300, anchor="w")
        sb = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.tree.yview,
                           style="Vertical.TScrollbar")
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.tree.tag_configure("wait", foreground=C["ink_mute"])
        self.tree.tag_configure("run", foreground=C["accent"])
        self.tree.tag_configure("ok", foreground=C["ok"])
        self.tree.tag_configure("err", foreground=C["err"])

        self.drop_hint = tk.Label(
            inner, text="提示：可直接將 .tex 拖曳到此視窗任何位置",
            font=F["small"], fg=C["ink_mute"], bg=C["surface"])
        self.drop_hint.pack(anchor="w", pady=(10, 0))

    def _build_settings_card(self, parent):
        card, inner = self._card(parent, "STEP 02", "輸出與文獻設定")
        card.grid(row=0, column=1, sticky="nsew", padx=(8, 0), pady=(0, 8))
        inner.columnconfigure(0, weight=1)

        row = 0
        row = self._field(
            inner, row, "輸出資料夾", self.output_dir, self.select_output_dir, "選擇",
            hint="留空則輸出至原 .tex 所在資料夾")
        row = self._field(
            inner, row, "參考文獻檔 (.bib)", self.bib_text, self.select_bib, "指定",
            hint="預設自動讀取 \\bibliography{…}；找不到時使用同資料夾的 references.bib",
            extra=lambda p: self._link(p, "清除指定，改回自動偵測", self.clear_bib,
                                       bg=C["surface"]))
        row = self._field(
            inner, row, "引用樣式 (.csl)", self.csl_path, self.select_csl, "選擇",
            hint="留空為 Pandoc 預設（Chicago 作者–年份）。需要 APA 等格式可至 Zotero 樣式庫下載 CSL",
            extra=lambda p: self._link(p, "開啟 Zotero 樣式庫", lambda: webbrowser.open(CSL_URL),
                                       bg=C["surface"]))
        row = self._field(
            inner, row, "Word 樣式範本 (.docx)", self.template_path, self.select_template, "選擇",
            hint="選填：沿用範本的字型、標題與段落樣式")

        tk.Checkbutton(
            inner, text=f"參考文獻標題使用「{REF_TITLE_ZH}」（關閉則為 References）",
            variable=self.ref_title_on, bg=C["surface"], activebackground=C["surface"],
            selectcolor=C["surface"], fg=C["ink"], font=F["body"], anchor="w",
        ).grid(row=row, column=0, columnspan=2, sticky="w", pady=(16, 0))

    def _build_action_bar(self, parent):
        bar = tk.Frame(parent, bg=C["canvas"])
        bar.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(4, 8))
        self.btn_convert = self._button(bar, "開始批次轉換為 Word (.docx)",
                                        self.start_conversion, primary=True)
        self.btn_convert.configure(font=F["h2"], padx=24, pady=10)
        self.btn_convert.pack(side="left")
        right = tk.Frame(bar, bg=C["canvas"])
        right.pack(side="left", fill="x", expand=True, padx=(18, 0))
        self.progress = ttk.Progressbar(right, style="Accent.Horizontal.TProgressbar",
                                        mode="determinate", maximum=1, value=0)
        self.progress.pack(fill="x")
        self.lbl_progress = tk.Label(right, text="待命中", font=F["small"],
                                     fg=C["ink_soft"], bg=C["canvas"], anchor="w")
        self.lbl_progress.pack(fill="x", pady=(6, 0))

    def _build_log_card(self, parent):
        card, inner = self._card(parent, "LOG", "執行紀錄")
        card.grid(row=2, column=0, columnspan=2, sticky="nsew", pady=(0, 18))
        term = tk.Frame(inner, bg=C["term_bg"])
        term.pack(fill="both", expand=True)
        self.log_text = tk.Text(
            term, height=8, bg=C["term_bg"], fg=C["term_fg"], relief="flat", bd=0,
            font=F["mono"], padx=14, pady=10, wrap="word", state="disabled",
            insertbackground=C["term_fg"], selectbackground="#1F2937",
        )
        sb = ttk.Scrollbar(term, orient="vertical", command=self.log_text.yview,
                           style="Vertical.TScrollbar")
        self.log_text.configure(yscrollcommand=sb.set)
        self.log_text.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.log_text.tag_configure("ok", foreground=C["term_ok"])
        self.log_text.tag_configure("warn", foreground=C["term_warn"])
        self.log_text.tag_configure("err", foreground=C["term_err"])
        self.log_text.tag_configure("info", foreground=C["term_info"])
        self.log_text.tag_configure("dim", foreground=C["term_dim"])

    # --- Pandoc 狀態 pill ---
    def _refresh_pandoc_pill(self):
        if self.pandoc_version:
            self.pill.config(text=f"●  {self.pandoc_version} 已就緒", fg=C["ok"], bg=C["ok_soft"],
                             cursor="arrow")
            self.pill.unbind("<Button-1>")
        else:
            self.pill.config(text="●  未偵測到 Pandoc（點此下載安裝）", fg=C["err"],
                             bg=C["err_soft"], cursor="hand2")
            self.pill.bind("<Button-1>", lambda e: webbrowser.open(PANDOC_URL))

    # --- 拖曳 ---
    def _bind_drop(self):
        if DND_AVAILABLE:
            self.root.drop_target_register(DND_FILES)
            self.root.dnd_bind("<<Drop>>", self._on_drop)

    def _on_drop(self, event):
        self.add_files(self.root.tk.splitlist(event.data))

    # --- 日誌（僅主執行緒操作 Text，背景執行緒透過 queue 傳遞）---
    def log(self, message, tag="info"):
        stamp = time.strftime("%H:%M:%S")
        self.log_text.config(state="normal")
        self.log_text.insert("end", f"[{stamp}] ", "dim")
        self.log_text.insert("end", message + "\n", tag)
        self.log_text.see("end")
        self.log_text.config(state="disabled")

    def _poll_events(self):
        try:
            while True:
                kind, *payload = self.events.get_nowait()
                if kind == "log":
                    self.log(*payload)
                elif kind == "status":
                    self._set_row_status(*payload)
                elif kind == "progress":
                    self._set_progress(*payload)
                elif kind == "done":
                    self._on_done(*payload)
        except queue.Empty:
            pass
        self.root.after(80, self._poll_events)

    # --- 檔案清單 ---
    def _refresh_count(self):
        n = len(self.files)
        self.count_text.set(f"已載入 {n} 個 .tex" if n else "尚未載入檔案")

    def add_files(self, paths):
        added = 0
        for raw in paths:
            path = os.path.normpath(raw)
            if not (os.path.isfile(path) and path.lower().endswith(".tex")):
                self.log(f"[略過] 非 .tex 檔案：{os.path.basename(path)}", "warn")
                continue
            if path in self.files:
                continue
            self.files.append(path)
            self.tree.insert("", "end", iid=path,
                             values=(os.path.basename(path), "待轉換", os.path.dirname(path)),
                             tags=("wait",))
            added += 1
        self._refresh_count()
        if added:
            self.log(f"已新增 {added} 個 .tex 檔案（共 {len(self.files)} 個）。", "ok")

    def select_files(self):
        files = filedialog.askopenfilenames(
            title="選擇 LaTeX 檔案", filetypes=[("LaTeX 檔案", "*.tex"), ("所有檔案", "*.*")])
        if files:
            self.add_files(files)

    def remove_selected(self):
        for iid in self.tree.selection():
            self.tree.delete(iid)
            if iid in self.files:
                self.files.remove(iid)
        self._refresh_count()

    def clear_files(self):
        self.tree.delete(*self.tree.get_children())
        self.files.clear()
        self._refresh_count()
        self.log("已清空待轉換列表。", "dim")

    # --- 設定 ---
    def _bib_auto_text(self):
        return "自動偵測（依 .tex 內的 \\bibliography 指令）"

    def select_output_dir(self):
        d = filedialog.askdirectory(title="選擇輸出資料夾")
        if d:
            self.output_dir.set(d)

    def select_bib(self):
        files = filedialog.askopenfilenames(
            title="選擇參考文獻檔", filetypes=[("BibTeX 檔案", "*.bib"), ("所有檔案", "*.*")])
        if files:
            self.bib_manual = [os.path.normpath(f) for f in files]
            self.bib_text.set("已指定：" + "、".join(os.path.basename(f) for f in self.bib_manual))
            self.log(f"已指定參考文獻檔：{', '.join(os.path.basename(f) for f in self.bib_manual)}", "info")

    def clear_bib(self):
        self.bib_manual = []
        self.bib_text.set(self._bib_auto_text())

    def select_csl(self):
        f = filedialog.askopenfilename(title="選擇引用樣式", filetypes=[("CSL 樣式", "*.csl"), ("所有檔案", "*.*")])
        if f:
            self.csl_path.set(os.path.normpath(f))

    def select_template(self):
        f = filedialog.askopenfilename(title="選擇 Word 參考樣式範本", filetypes=[("Word 文件", "*.docx")])
        if f:
            self.template_path.set(os.path.normpath(f))

    # --- 轉換 ---
    def _set_row_status(self, iid, text, tag):
        if iid in self.tree.get_children():
            self.tree.set(iid, "status", text)
            self.tree.item(iid, tags=(tag,))

    def _set_progress(self, value, text):
        self.progress["value"] = value
        self.lbl_progress.config(text=text)

    def start_conversion(self):
        if self.busy:
            return
        if not self.files:
            messagebox.showwarning("提示", "請先選擇或拖曳至少一個 .tex 檔案。")
            return
        if not shutil.which("pandoc"):
            messagebox.showerror("缺少 Pandoc", "找不到 pandoc 指令，請先安裝後重新開啟程式。")
            return

        settings = {
            "output_dir": self.output_dir.get(),
            "template": self.template_path.get(),
            "csl": self.csl_path.get(),
            "bib_manual": list(self.bib_manual),
            "ref_title": REF_TITLE_ZH if self.ref_title_on.get() else "",
            "ref_title_effective": REF_TITLE_ZH if self.ref_title_on.get() else REF_TITLE_DEFAULT,
        }
        self.busy = True
        self.btn_convert.config(state="disabled", text="轉換進行中…")
        for iid in self.files:
            self._set_row_status(iid, "等待", "wait")
        self.progress.config(maximum=len(self.files))
        self._set_progress(0, f"0 / {len(self.files)}")
        self.log("—— 開始批次轉換 ——", "info")
        threading.Thread(target=self._worker, args=(list(self.files), settings), daemon=True).start()

    def _worker(self, files, s):
        ok_n = fail_n = 0
        total = len(files)
        for idx, tex in enumerate(files, 1):
            name = os.path.basename(tex)
            self.events.put(("status", tex, "轉換中", "run"))
            tex_dir = os.path.dirname(tex)
            target_dir = s["output_dir"] or tex_dir
            docx = os.path.join(target_dir, os.path.splitext(name)[0] + ".docx")

            try:
                os.makedirs(target_dir, exist_ok=True)
                bibs = s["bib_manual"] or detect_bib_files(tex)
                if bibs:
                    self.events.put(("log", f"[{name}] 參考文獻檔：{', '.join(os.path.basename(b) for b in bibs)}", "info"))
                elif has_citations(tex):
                    self.events.put(("log", f"[{name}] 偵測到 \\cite 但找不到 .bib，文獻不會出現在 Word。請按「指定」選擇 .bib。", "warn"))

                cmd = build_pandoc_command(tex, docx, bibs, s["csl"], s["template"], s["ref_title"])
                self.events.put(("log", f"正在轉換：{name} ...", "dim"))
                result = subprocess.run(
                    cmd, cwd=tex_dir, capture_output=True, text=True,
                    encoding="utf-8", errors="replace", creationflags=CREATE_NO_WINDOW,
                )
            except FileNotFoundError:
                self.events.put(("log", "[嚴重錯誤] 找不到 pandoc，已中止。", "err"))
                break
            except Exception as e:  # noqa: BLE001
                self.events.put(("log", f"[例外錯誤] {name}：{e}", "err"))
                fail_n += 1
                self.events.put(("status", tex, "失敗", "err"))
                self.events.put(("progress", idx, f"{idx} / {total}"))
                continue

            for line in result.stderr.splitlines():
                if line.strip():
                    tag = "warn" if "WARNING" in line else ("err" if "ERROR" in line else "dim")
                    self.events.put(("log", line, tag))

            if result.returncode == 0 and os.path.isfile(docx):
                if bibs:
                    if docx_has_bibliography(docx, s["ref_title_effective"]):
                        self.events.put(("log", f"[驗證] {name}：Word 內已含參考文獻清單。", "ok"))
                    else:
                        self.events.put(("log", f"[提醒] {name}：未在 Word 找到參考文獻區段，請確認 \\cite 的 key 與 .bib 相符。", "warn"))
                self.events.put(("log", f"[成功] {name} → {docx}", "ok"))
                ok_n += 1
                self.events.put(("status", tex, "完成", "ok"))
            else:
                self.events.put(("log", f"[失敗] {name}（返回碼 {result.returncode}）", "err"))
                fail_n += 1
                self.events.put(("status", tex, "失敗", "err"))
            self.events.put(("progress", idx, f"{idx} / {total}　成功 {ok_n}　失敗 {fail_n}"))

        self.events.put(("done", ok_n, fail_n))

    def _on_done(self, ok_n, fail_n):
        self.busy = False
        self.btn_convert.config(state="normal", text="開始批次轉換為 Word (.docx)")
        self.log("—— 批次作業完成 ——", "info")
        self.log(f"成功：{ok_n} 筆，失敗：{fail_n} 筆。", "ok" if fail_n == 0 else "warn")
        messagebox.showinfo("完成", f"轉換完成！\n成功：{ok_n} 筆\n失敗：{fail_n} 筆")


def main():
    if os.name == "nt":
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)  # 高 DPI 螢幕清晰顯示
        except Exception:  # noqa: BLE001
            pass
    root = TkinterDnD.Tk() if DND_AVAILABLE else tk.Tk()
    ConverterApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
