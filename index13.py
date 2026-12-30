# PDF翻译方案改进，用pdf2docx处理，并加入背景板功能。

import os
import json
import re
import shutil
from xml.sax.saxutils import escape
import urllib.request
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import time
import threading
import queue
import stat
import sys
import fitz
fitz.no_recommend_layout()  # 关闭 find_tables 的控制台"pymupdf_layout"推荐提示

import xlwings as xw
from docx import Document
from docx.shared import Pt
from pptx import Presentation

# ==========================
# 配置
# ==========================

# 42和43并用，但如果43没能正常运行，模型名会变成qwen36
API_URL = "http://10.237.192.42:8000/v1/chat/completions"
MODEL_NAME = "qwen3.6-35b-a3b"

# 备用1
# API_URL = "http://10.237.192.46:8000/v1/chat/completions"
# MODEL_NAME = "qwen3.6-35b-a3b"
# 备用2
# API_URL = "http://10.237.192.41:11434/v1/chat/completions"
# MODEL_NAME = "qwen3.6:35b"
# 备用3
# API_URL = "http://10.237.192.48:8000/v1/chat/completions"
# MODEL_NAME = "qwen3.6-35b-a3b"

REQUEST_TIMEOUT = 1200

# ★ 模型思考模式开关（重要）：
#   False = 关闭模型"思考"——翻译速度快约 10 倍以上（实测 39.6s → 2.7s/批）；
#   True  = 恢复默认思考模式（如果发现关闭后翻译质量明显变差，改回 True 即可）；
#   本参数通过请求体 chat_template_kwargs.enable_thinking 传给 vLLM 服务端。
ENABLE_THINKING = False

# 批量翻译的并发线程数（并发逐条翻译，控制总耗时；如服务端压力大可调小）
BATCH_CONCURRENCY = 4

MAX_BATCH_CHARS = 4000
SINGLE_TEXT_THRESHOLD = 1000

# 当前程序版本（发版时改这里，并同步改共享目录的 version.json）
APP_VERSION = "5.1"

# 新版本信息存放目录（共享路径；如路径变化改这里即可）
UPDATE_SHARE_DIR = r"\\10.237.105.210\install\AI\Office AI翻译工具V5"
# UPDATE_SHARE_DIR = r"\\10.237.105.210\install\AI\Office AI翻译工具 (ip-48)"
UPDATE_VERSION_FILE = os.path.join(UPDATE_SHARE_DIR, "version.json")

# 更新提示图标（相对程序目录；打包时随 spec 的 datas 进入 _internal/icon/）
UPDATE_ICON = "icon/download.png"

# 全局变量储存
root = None
log_box = None
SOURCE_PATH = ""
SOURCE_TYPE = ""
TARGET_LANG = ""
cache = {}
last_lang = ""
istranslating = False
translation_button = None
update_frame = None
_update_label = None
_status_label = None
_progress_bar = None
FORCE_OCR = False  # 强制OCR识别（忽略文字层，按扫描件处理）

# ==========================
# 版本与更新检查（仅提示，不自动下载/替换）
# ==========================
def _resource_path(rel_path):
    """资源路径：兼容开发运行与 PyInstaller 打包（onedir 下 _MEIPASS 指向 _internal）"""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, rel_path)


def _version_tuple(v):
    """'5.1' / 'v5.1.2' → (5, 1, 0)；非数字段按 0（便于大小比较）"""
    parts = re.split(r"[.\-_]", str(v).strip().lstrip("vV"))
    out = []
    for p in parts[:3]:
        m = re.sub(r"\D", "", p)
        out.append(int(m) if m else 0)
    while len(out) < 3:
        out.append(0)
    return tuple(out)


def _check_update():
    """读共享目录的 version.json；有新版本返回 (最新版本, 说明)，否则 None。任何失败静默。"""
    try:
        if not os.path.exists(UPDATE_VERSION_FILE):
            return None
        with open(UPDATE_VERSION_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        latest = str(data.get("version", "")).strip()
        if latest and _version_tuple(latest) > _version_tuple(APP_VERSION):
            return latest, str(data.get("notes", "") or "")
    except Exception as e:
        log(f"  更新检查失败：{e}")
    return None


def _check_update_async():
    """后台线程检查更新（SMB 不可达时 open 可能阻塞数十秒，绝不能放主线程）"""
    def _work():
        result = _check_update()
        if result and root is not None:
            try:
                root.after(0, lambda: _show_update_hint(*result))
            except Exception:
                pass
    threading.Thread(target=_work, daemon=True).start()


def _show_update_hint(latest, notes=""):
    """主线程：在标题栏右侧以胶囊样式显示"发现新版本"提示"""
    try:
        if update_frame is not None:
            if _update_label is not None:
                _update_label.config(text=f"发现新版本 v{latest} · 点击打开")
            update_frame.pack(side="right", padx=(12, 0), pady=(2, 0))
            note_msg = f"（{notes.strip()}）" if notes and str(notes).strip() else ""
            log(f"  发现新版本 v{latest}{note_msg}（当前 v{APP_VERSION}），点击右上角提示可打开目录")
    except Exception:
        pass


def _open_update_dir(_event=None):
    """点击更新提示：后台检查共享路径后打开目录；打不开按约定文案提示"""
    def _work():
        try:
            ok = os.path.isdir(UPDATE_SHARE_DIR)
        except Exception:
            ok = False

        def _done():
            if ok:
                try:
                    os.startfile(UPDATE_SHARE_DIR)
                except Exception:
                    messagebox.showerror(
                        "无法打开",
                        "无法打开新版本存放路径：\n" + UPDATE_SHARE_DIR)
            else:
                messagebox.showerror(
                    "无法访问路径",
                    "无法访问路径 " + UPDATE_SHARE_DIR + "\n"
                    "可能是新版本存放路径发生了变化或是网络问题。")
        try:
            root.after(0, _done)
        except Exception:
            pass
    threading.Thread(target=_work, daemon=True).start()


# ==========================
# GUI（现代浅色卡片式响应式布局，支持 Windows 高分屏）
# ==========================
LANGUAGES = ["英文", "中文", "日语", "泰语", "韩语", "法语", "德语", "西班牙语", "俄语", "意大利语", "葡萄牙语"]

_UI_PALETTE = {
    "bg": "#F3F6FA",
    "card": "#FFFFFF",
    "border": "#E2E8F0",
    "input_bg": "#F8FAFC",
    "input_border": "#CBD5E1",
    "primary": "#2563EB",
    "primary_hover": "#1D4ED8",
    "primary_press": "#1E40AF",
    "primary_disabled": "#94A3B8",
    "sec_bg": "#F8FAFC",
    "sec_hover": "#EFF6FF",
    "sec_border": "#CBD5E1",
    "text": "#0F172A",
    "text_sub": "#475569",
    "text_muted": "#64748B",
    "badge_bg": "#DBEAFE",
    "badge_fg": "#1D4ED8",
    "ok": "#15803D",
    "warn": "#B45309",
    "err": "#DC2626",
    "log_bg": "#FAFBFD",
}


def _reset_gui_after_translate(had_error=False):
    """线程安全地恢复翻译按钮、进度条与状态指示（无界面测试下静默跳过）"""
    if root is None:
        return
    def _do():
        try:
            if translation_button is not None:
                translation_button.config(
                    state=tk.NORMAL, text="开始翻译",
                    bg=_UI_PALETTE["primary"], fg="#FFFFFF", cursor="hand2"
                )
            if _progress_bar is not None:
                _progress_bar.stop()
                _progress_bar.pack_forget()
            if _status_label is not None:
                if had_error:
                    _status_label.config(text="● 任务异常，请查看日志", fg=_UI_PALETTE["err"])
                else:
                    _status_label.config(text="● 全部任务已完成", fg=_UI_PALETTE["ok"])
        except Exception:
            pass
    try:
        root.after(0, _do)
    except Exception:
        pass


def get_user_config():

    global root, log_box, translation_button, update_frame, _update_label, _status_label, _progress_bar

    # 仅在启动真实 GUI 时开启 Windows High-DPI 感知，避免无界面测试受影响
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass

    P = _UI_PALETTE
    UI_FONT = "Microsoft YaHei UI"
    MONO_FONT = "Microsoft YaHei UI"

    root = tk.Tk()
    root.title(f"Office AI 文档翻译工具  v{APP_VERSION}")
    root.configure(bg=P["bg"])

    dpi_scale = max(root.winfo_fpixels("1i") / 96.0, 1.0)
    win_w = int(840 * min(dpi_scale, 1.25))
    win_h = int(670 * min(dpi_scale, 1.25))
    scr_w = root.winfo_screenwidth()
    scr_h = root.winfo_screenheight()
    win_w = min(win_w, max(scr_w - 40, 720))
    win_h = min(win_h, max(scr_h - 80, 560))
    pos_x = max((scr_w - win_w) // 2, 0)
    pos_y = max((scr_h - win_h) // 2 - 15, 0)
    root.geometry(f"{win_w}x{win_h}+{pos_x}+{pos_y}")
    root.minsize(740, 580)
    root.resizable(True, True)

    # 定制 ttk 现代浅色样式
    style = ttk.Style(root)
    try:
        style.theme_use("clam")
    except Exception:
        pass
    style.configure(
        "Modern.TCombobox",
        fieldbackground=P["input_bg"],
        background=P["input_bg"],
        foreground=P["text"],
        bordercolor=P["input_border"],
        lightcolor=P["input_bg"],
        darkcolor=P["input_bg"],
        arrowcolor=P["text_sub"],
        padding=(8, 4),
    )
    style.map(
        "Modern.TCombobox",
        fieldbackground=[("readonly", P["input_bg"]), ("focus", "#FFFFFF")],
        bordercolor=[("focus", P["primary"]), ("hover", "#94A3B8")],
        selectbackground=[("readonly", P["input_bg"])],
        selectforeground=[("readonly", P["text"])],
    )
    root.option_add("*TCombobox*Listbox.font", (UI_FONT, 9))
    root.option_add("*TCombobox*Listbox.background", "#FFFFFF")
    root.option_add("*TCombobox*Listbox.selectBackground", P["badge_bg"])
    root.option_add("*TCombobox*Listbox.selectForeground", P["badge_fg"])
    style.configure(
        "Modern.Horizontal.TProgressbar",
        troughcolor=P["border"],
        background=P["primary"],
        bordercolor=P["border"],
        lightcolor=P["primary"],
        darkcolor=P["primary"],
        thickness=5,
    )
    style.configure(
        "Modern.Vertical.TScrollbar",
        background="#CBD5E1",
        troughcolor=P["log_bg"],
        bordercolor=P["log_bg"],
        arrowcolor=P["text_muted"],
        gripcount=0,
    )
    style.map("Modern.Vertical.TScrollbar", background=[("active", "#94A3B8")])

    def _make_card(parent, pad_x=16, pad_y=12):
        card = tk.Frame(
            parent, bg=P["card"],
            highlightbackground=P["border"], highlightthickness=1, bd=0,
        )
        inner = tk.Frame(card, bg=P["card"])
        inner.pack(fill="both", expand=True, padx=pad_x, pady=pad_y)
        return card, inner

    def _make_entry(parent, textvariable, font_size=9):
        wrap = tk.Frame(
            parent, bg=P["input_bg"],
            highlightbackground=P["input_border"], highlightcolor=P["primary"],
            highlightthickness=1, bd=0,
        )
        ent = tk.Entry(
            wrap, textvariable=textvariable, font=(UI_FONT, font_size),
            bg=P["input_bg"], fg=P["text"], insertbackground=P["primary"],
            relief="flat", bd=0,
        )
        ent.pack(fill="x", expand=True, padx=8, pady=5)
        ent.bind("<FocusIn>", lambda _e: (wrap.config(bg="#FFFFFF", highlightbackground=P["primary"]), ent.config(bg="#FFFFFF")))
        ent.bind("<FocusOut>", lambda _e: (wrap.config(bg=P["input_bg"], highlightbackground=P["input_border"]), ent.config(bg=P["input_bg"])))
        return wrap, ent

    def _make_sec_btn(parent, text, command, padx=12, pady=4):
        wrap = tk.Frame(
            parent, bg=P["sec_border"], bd=0, highlightthickness=0,
        )
        btn = tk.Button(
            wrap, text=text, command=command, font=(UI_FONT, 9),
            bg=P["sec_bg"], fg=P["text_sub"],
            activebackground=P["badge_bg"], activeforeground=P["badge_fg"],
            relief="flat", bd=0, padx=padx, pady=pady, cursor="hand2",
        )
        btn.pack(padx=1, pady=1)
        btn.bind("<Enter>", lambda _e: (btn.config(bg=P["sec_hover"], fg=P["primary"]), wrap.config(bg="#93C5FD")))
        btn.bind("<Leave>", lambda _e: (btn.config(bg=P["sec_bg"], fg=P["text_sub"]), wrap.config(bg=P["sec_border"])))
        return wrap, btn

    # 主容器（响应式 grid）
    shell = tk.Frame(root, bg=P["bg"])
    shell.pack(fill="both", expand=True, padx=18, pady=14)
    shell.grid_columnconfigure(0, weight=1)
    shell.grid_rowconfigure(4, weight=1)  # 日志卡片随窗口拉伸

    # -------- 1. 顶部标题栏 --------
    header = tk.Frame(shell, bg=P["bg"])
    header.grid(row=0, column=0, sticky="ew", pady=(0, 12))

    title_left = tk.Frame(header, bg=P["bg"])
    title_left.pack(side="left", fill="x", expand=True)

    title_row = tk.Frame(title_left, bg=P["bg"])
    title_row.pack(anchor="w")
    tk.Label(
        title_row, text="Office AI 文档翻译工具",
        font=(UI_FONT, 14, "bold"), bg=P["bg"], fg=P["text"],
    ).pack(side="left")
    tk.Label(
        title_row, text=f" v{APP_VERSION} ",
        font=(UI_FONT, 8, "bold"), bg=P["badge_bg"], fg=P["badge_fg"],
        padx=5, pady=1,
    ).pack(side="left", padx=(8, 0), pady=(2, 0))

    tk.Label(
        title_left,
        text="保留原版排版样式 · 支持 Excel / Word / PPT / PDF（自动识别扫描件与隐藏 OCR 层）",
        font=(UI_FONT, 9), bg=P["bg"], fg=P["text_muted"],
    ).pack(anchor="w", pady=(3, 0))

    # 更新提示胶囊（默认隐藏，发现新版本才在标题栏右侧出现）
    update_frame = tk.Frame(
        header, bg="#EFF6FF", highlightbackground="#93C5FD",
        highlightthickness=1, padx=10, pady=5, cursor="hand2",
    )
    try:
        _update_icon_img = tk.PhotoImage(file=_resource_path(UPDATE_ICON))
        _icon_label = tk.Label(update_frame, image=_update_icon_img, bg="#EFF6FF", cursor="hand2")
        _icon_label.image = _update_icon_img
        _icon_label.pack(side="left")
        _icon_label.bind("<Button-1>", _open_update_dir)
    except Exception:
        _update_icon_img = None
    _update_label = tk.Label(
        update_frame, text="有新版本可用", fg=P["primary_hover"], bg="#EFF6FF",
        font=(UI_FONT, 9, "bold"), cursor="hand2",
    )
    _update_label.pack(side="left", padx=(5, 0))
    _update_label.bind("<Button-1>", _open_update_dir)
    update_frame.bind("<Button-1>", _open_update_dir)
    update_frame.pack_forget()

    # -------- 2. 卡片 1：源文件与翻译选项 --------
    src_card, src_in = _make_card(shell, pad_x=16, pad_y=12)
    src_card.grid(row=1, column=0, sticky="ew", pady=(0, 10))
    src_in.grid_columnconfigure(1, weight=1)

    path_var = tk.StringVar()
    mode_var = tk.StringVar(value="file")

    lbl_row1 = tk.Frame(src_in, bg=P["card"])
    lbl_row1.grid(row=0, column=0, sticky="w", padx=(0, 10))
    tk.Label(lbl_row1, text="待译路径", font=(UI_FONT, 9, "bold"), bg=P["card"], fg=P["text_sub"]).pack(side="left")
    mode_badge = tk.Label(
        lbl_row1, text="未选择", font=(UI_FONT, 8),
        bg="#F1F5F9", fg=P["text_muted"], padx=5, pady=1,
    )
    mode_badge.pack(side="left", padx=(6, 0))

    path_wrap, _path_entry = _make_entry(src_in, path_var)
    path_wrap.grid(row=0, column=1, sticky="ew", padx=(0, 8))

    def _sync_mode_badge(*_args):
        p = path_var.get().strip()
        if not p:
            mode_badge.config(text="未选择", bg="#F1F5F9", fg=P["text_muted"])
            return
        if os.path.isdir(p):
            mode_var.set("folder")
            mode_badge.config(text="文件夹", bg="#EDE9FE", fg="#6D28D9")
        else:
            mode_var.set("file")
            mode_badge.config(text="单文件", bg=P["badge_bg"], fg=P["badge_fg"])

    path_var.trace_add("write", _sync_mode_badge)

    def choose_file():
        filename = filedialog.askopenfilename(
            title="请选择待翻译文件",
            filetypes=[
                ("Office 与 PDF 文件", "*.xlsx *.xlsm *.xls *.docx *.pptx *.doc *.ppt *.pdf"),
                ("所有文件", "*.*"),
            ],
        )
        if filename:
            mode_var.set("file")
            path_var.set(filename)

    def choose_folder():
        folder = filedialog.askdirectory(title="请选择待翻译文件夹")
        if folder:
            mode_var.set("folder")
            path_var.set(folder)

    def open_selected_dir():
        p = path_var.get().strip()
        target = p if os.path.isdir(p) else (os.path.dirname(p) if p else "")
        if target and os.path.isdir(target):
            try:
                os.startfile(target)
            except Exception as e:
                messagebox.showerror("无法打开", f"打开目录失败：{e}")
        else:
            messagebox.showinfo("提示", "请先选择有效的文件或文件夹路径。")

    btn_group = tk.Frame(src_in, bg=P["card"])
    btn_group.grid(row=0, column=2, sticky="e")
    w_bf, _ = _make_sec_btn(btn_group, "选择文件", choose_file)
    w_bf.pack(side="left", padx=(0, 6))
    w_bd, _ = _make_sec_btn(btn_group, "选择文件夹", choose_folder)
    w_bd.pack(side="left", padx=(0, 6))
    w_bo, _ = _make_sec_btn(btn_group, "打开目录", open_selected_dir, padx=10)
    w_bo.pack(side="left")

    # 卡片分隔细线
    tk.Frame(src_in, bg="#F1F5F9", height=1).grid(row=1, column=0, columnspan=3, sticky="ew", pady=10)

    # 第二行：目标语言与开关
    opt_row = tk.Frame(src_in, bg=P["card"])
    opt_row.grid(row=2, column=0, columnspan=3, sticky="ew")

    tk.Label(opt_row, text="目标语言", font=(UI_FONT, 9, "bold"), bg=P["card"], fg=P["text_sub"]).pack(side="left", padx=(0, 10))
    lang_box = ttk.Combobox(opt_row, values=LANGUAGES, width=14, state="readonly", style="Modern.TCombobox", font=(UI_FONT, 9))
    lang_box.pack(side="left")
    lang_box.current(2)

    tk.Frame(opt_row, bg=P["border"], width=1, height=20).pack(side="left", padx=18)

    # 模型思考模式：默认关闭（提速约 10 倍）；若发现翻译质量差可勾选恢复
    think_var = tk.BooleanVar(master=root, value=False)
    tk.Checkbutton(
        opt_row, text="深度思考（开启后会显著降速）", variable=think_var,
        bg=P["card"], activebackground=P["card"], fg=P["text_sub"],
        selectcolor="#FFFFFF", font=(UI_FONT, 9), cursor="hand2", bd=0,
    ).pack(side="left", padx=(0, 18))

    # 强制OCR：对"有文本层但不可靠"的PDF（如扫描件+OCR文字层），忽略文字层重新识别
    force_ocr_var = tk.BooleanVar(master=root, value=False)
    tk.Checkbutton(
        opt_row, text="强制 OCR 识别（忽略原 PDF 文字层）", variable=force_ocr_var,
        bg=P["card"], activebackground=P["card"], fg=P["text_sub"],
        selectcolor="#FFFFFF", font=(UI_FONT, 9), cursor="hand2", bd=0,
    ).pack(side="left")

    # -------- 3. 卡片 2：模型服务配置 --------
    cfg_card, cfg_in = _make_card(shell, pad_x=16, pad_y=11)
    cfg_card.grid(row=2, column=0, sticky="ew", pady=(0, 10))
    cfg_in.grid_columnconfigure(1, weight=3)
    cfg_in.grid_columnconfigure(3, weight=2)

    tk.Label(cfg_in, text="API 地址", font=(UI_FONT, 9, "bold"), bg=P["card"], fg=P["text_sub"]).grid(row=0, column=0, sticky="w", padx=(0, 10))
    api_var = tk.StringVar(value=API_URL)
    api_wrap, _api_entry = _make_entry(cfg_in, api_var)
    api_wrap.grid(row=0, column=1, sticky="ew", padx=(0, 18))

    tk.Label(cfg_in, text="模型名称", font=(UI_FONT, 9, "bold"), bg=P["card"], fg=P["text_sub"]).grid(row=0, column=2, sticky="w", padx=(0, 10))
    model_var = tk.StringVar(value=MODEL_NAME)
    model_wrap, _model_entry = _make_entry(cfg_in, model_var)
    model_wrap.grid(row=0, column=3, sticky="ew")

    # -------- 4. 主操作与状态栏 --------
    act_bar = tk.Frame(shell, bg=P["bg"])
    act_bar.grid(row=3, column=0, sticky="ew", pady=(2, 10))

    def start():
        global SOURCE_PATH, SOURCE_TYPE, TARGET_LANG, istranslating
        global API_URL, MODEL_NAME, ENABLE_THINKING, FORCE_OCR

        raw_path = path_var.get().strip()
        if not raw_path or not os.path.exists(raw_path):
            messagebox.showwarning("提示", "请先选择有效的文件或文件夹路径。")
            return

        SOURCE_PATH = raw_path
        SOURCE_TYPE = "folder" if os.path.isdir(raw_path) else "file"
        TARGET_LANG = lang_box.get()
        ENABLE_THINKING = bool(think_var.get())
        FORCE_OCR = bool(force_ocr_var.get())

        # 允许用户修改API地址与模型名称（留空则保持原有配置）
        if api_var.get().strip():
            API_URL = api_var.get().strip()
        if model_var.get().strip():
            MODEL_NAME = model_var.get().strip()

        if not istranslating:
            istranslating = True
            translation_button.config(
                state=tk.DISABLED, text="翻译处理中...",
                bg=P["primary_disabled"], fg="#FFFFFF", cursor="arrow",
            )
            _status_label.config(text="● 正在翻译处理中，请稍候...", fg=P["primary"])
            _progress_bar.pack(side="left", padx=(12, 0))
            _progress_bar.start(14)
            threading.Thread(target=translate_worker, daemon=True).start()

    translation_button = tk.Button(
        act_bar, text="开始翻译", command=start,
        font=(UI_FONT, 10, "bold"), bg=P["primary"], fg="#FFFFFF",
        activebackground=P["primary_press"], activeforeground="#FFFFFF",
        disabledforeground="#FFFFFF", relief="flat", bd=0,
        padx=28, pady=7, cursor="hand2",
    )
    translation_button.pack(side="left")
    translation_button.bind(
        "<Enter>",
        lambda _e: (not istranslating) and translation_button.config(bg=P["primary_hover"]),
    )
    translation_button.bind(
        "<Leave>",
        lambda _e: (not istranslating) and translation_button.config(bg=P["primary"]),
    )

    _status_label = tk.Label(
        act_bar, text="● 就绪", font=(UI_FONT, 9),
        bg=P["bg"], fg=P["text_muted"],
    )
    _status_label.pack(side="left", padx=(14, 0))

    _progress_bar = ttk.Progressbar(
        act_bar, mode="indeterminate", length=150,
        style="Modern.Horizontal.TProgressbar",
    )
    # 空闲时隐藏

    def clear_log():
        try:
            log_box.delete("1.0", tk.END)
        except Exception:
            pass

    w_clr, _ = _make_sec_btn(act_bar, "清空日志", clear_log, padx=12, pady=4)
    w_clr.pack(side="right", pady=2)

    # -------- 5. 卡片 3：运行日志终端（随窗口自由拉伸） --------
    log_card, log_in = _make_card(shell, pad_x=14, pad_y=10)
    log_card.grid(row=4, column=0, sticky="nsew")
    log_in.grid_columnconfigure(0, weight=1)
    log_in.grid_rowconfigure(1, weight=1)

    log_hdr = tk.Frame(log_in, bg=P["card"])
    log_hdr.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 6))
    tk.Label(log_hdr, text="运行日志", font=(UI_FONT, 9, "bold"), bg=P["card"], fg=P["text_sub"]).pack(side="left")
    tk.Label(
        log_hdr, text="PDF 默认输出：PDF 版 + Word 版 + 高保真背景版（扫描件自动跳过 Word 版）",
        font=(UI_FONT, 8), bg=P["card"], fg=P["text_muted"],
    ).pack(side="right")

    log_frame = tk.Frame(
        log_in, bg=P["log_bg"],
        highlightbackground=P["border"], highlightthickness=1, bd=0,
    )
    log_frame.grid(row=1, column=0, sticky="nsew")
    log_frame.grid_columnconfigure(0, weight=1)
    log_frame.grid_rowconfigure(0, weight=1)

    log_box = tk.Text(
        log_frame, font=(MONO_FONT, 9),
        bg=P["log_bg"], fg="#1E293B",
        relief="flat", bd=0, wrap="word",
        padx=10, pady=8, spacing1=2, spacing3=2,
        insertbackground=P["primary"],
    )
    log_box.grid(row=0, column=0, sticky="nsew")

    log_scroll = ttk.Scrollbar(
        log_frame, orient="vertical", command=log_box.yview,
        style="Modern.Vertical.TScrollbar",
    )
    log_scroll.grid(row=0, column=1, sticky="ns")
    log_box.configure(yscrollcommand=log_scroll.set)

    # 日志分级着色标签
    log_box.tag_config("ok", foreground=P["ok"])
    log_box.tag_config("warn", foreground=P["warn"])
    log_box.tag_config("err", foreground=P["err"])
    log_box.tag_config("head", foreground=P["badge_fg"], font=(MONO_FONT, 9, "bold"))
    log_box.tag_config("meta", foreground=P["text_muted"])

    def on_close():
        root.destroy()

    root.protocol("WM_DELETE_WINDOW", on_close)

    # 启动 1.5 秒后后台检查（不阻塞 UI）
    root.after(1500, _check_update_async)
    root.after(120, _poll_log)   # 启动日志队列轮询（必须在 mainloop 之前）
    root.mainloop()

# ==========================
# 日志函数（线程安全：工作线程只写队列，主线程轮询刷新 Tk 控件）
# ==========================
_log_queue = queue.Queue()


def log(*args):

    msg = " ".join(
        str(x)
        for x in args
    )

    _log_queue.put(msg)


def _poll_log():
    """主线程日志轮询：从队列取消息刷新到日志框，并按关键字自动着色"""
    try:
        while True:
            msg = _log_queue.get_nowait()
            tag = None
            if "✅" in msg or "全部任务完成" in msg:
                tag = "ok"
            elif "❌" in msg or "失败" in msg or "程序异常" in msg:
                tag = "err"
            elif "⚠" in msg:
                tag = "warn"
            elif "====" in msg or msg.startswith("开始处理:"):
                tag = "head"
            elif msg.startswith("  ["):
                tag = "meta"
            if tag and isinstance(log_box, tk.Text):
                log_box.insert(tk.END, msg + "\n", tag)
            else:
                log_box.insert(tk.END, msg + "\n")
            log_box.see(tk.END)
    except queue.Empty:
        pass
    except Exception:
        pass
    try:
        if root is not None:
            root.after(120, _poll_log)
    except Exception:
        pass

# ==========================
# 翻译函数
# ==========================
# 模型把 system 提示词混入译文的特征片段（实测中→中时模型会复读提示词，
# 如"请将用户输入翻译成中文。保持原意…"，用长片段检测以降低误伤）
_PROMPT_MARKERS = ('你是一个专业翻译引擎', '专业办公与技术文档翻译引擎', '请将用户输入翻译成', '请将用户输入准确翻译成',
                   '只输出翻译结果，不要解释', '切勿音译为片假名',
                   'professional translation engine', 'Only output the translation',
                   'Keep the original meaning', '不要添加引号')

# 记录当前 API 节点是否支持多模态图片输入（按 URL 缓存，避免重复探测拖慢速度）
_VLM_SUPPORT_CACHE = {}


def _can_reach_api_fast(api_url, timeout=1.2):
    """快速 TCP 探测内网 API 是否可达（离线/开 VPN 时 1s 内跳过，避免阻塞）"""
    if not api_url:
        return False
    if _VLM_SUPPORT_CACHE.get(api_url) is False:
        return False
    try:
        import socket
        from urllib.parse import urlparse
        u = urlparse(api_url)
        host = u.hostname
        port = u.port or (443 if u.scheme == "https" else 80)
        if not host:
            return False
        with socket.create_connection((host, port), timeout=timeout):
            return True
    except Exception:
        _VLM_SUPPORT_CACHE[api_url] = False
        return False


def _vlm_ocr_crop(crop_rgb_arr):
    """调用当前多模态 LLM API 对低置信度/手写切片做 OCR 复核。
    若节点不可达或未启用视觉编码器（返回 400/404/415/422/501），自动缓存禁用并回退本地 OCR。"""
    if not API_URL or crop_rgb_arr is None or getattr(crop_rgb_arr, "size", 0) == 0:
        return None
    if _VLM_SUPPORT_CACHE.get(API_URL) is False:
        return None
    if not _can_reach_api_fast(API_URL):
        return None
    try:
        import base64
        import io
        import urllib.error
        from PIL import Image

        img = Image.fromarray(crop_rgb_arr)
        if img.height < 56:
            scale_up = 2
            img = img.resize((max(img.width * scale_up, 1), max(img.height * scale_up, 1)), Image.BICUBIC)
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        b64 = base64.b64encode(buf.getvalue()).decode("ascii")

        payload = {
            "model": MODEL_NAME,
            "messages": [
                {
                    "role": "user",
                    "content": [
                        {"type": "image_url", "image_url": {"url": f"data:image/png;base64,{b64}"}},
                        {
                            "type": "text",
                            "text": (
                                "请精确识别图片中的文字（含手写签名、日期或编号），"
                                "只输出识别出的原始文字本身，不要解释、不要加引号或Markdown；"
                                "若图片空白无字请只输出EMPTY。"
                            ),
                        },
                    ],
                }
            ],
            "temperature": 0.0,
            "stream": False,
            "chat_template_kwargs": {"enable_thinking": False},
        }
        req = urllib.request.Request(
            API_URL,
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=25) as resp:
            result = json.loads(resp.read().decode("utf-8"))
        _VLM_SUPPORT_CACHE[API_URL] = True
        raw = (result["choices"][0]["message"]["content"] or "").strip()
        raw = raw.strip("`'\"“”‘’ \t\r\n")
        if not raw or raw.upper() == "EMPTY":
            return None
        if any(mk in raw for mk in _PROMPT_MARKERS) or len(raw) > 60:
            return None
        return re.sub(r"\s+", " ", raw).strip() or None
    except urllib.error.HTTPError as e:
        if e.code in (400, 404, 415, 422, 501):
            _VLM_SUPPORT_CACHE[API_URL] = False
            log("  [OCR复核] 当前模型节点不支持图片输入，保持纯本地OCR")
        return None
    except Exception:
        return None


def _sanitize_single_line_translation(src_text, out_text):
    """防护1.5：原文无换行时，禁止模型擅自拆成多行或输出'原文\\n→ 译文'对照（261009 出席者重叠根因）"""
    if "\n" in src_text or ("\n" not in out_text and "\r" not in out_text):
        return out_text
    out_lines = [ln.strip() for ln in out_text.splitlines() if ln.strip()]
    if len(out_lines) == 2 and re.match(r"^(?:->|→|⇒|译文[:：])\s*\S+", out_lines[1]):
        return re.sub(r"^(?:->|→|⇒|译文[:：])\s*", "", out_lines[1]).strip()
    return re.sub(r"[ \t\xa0]*[\r\n]+[ \t\xa0]*", "  ", out_text).strip()


def qwen_translate(text, target_lang="中文"):

    if not text or not str(text).strip():return ""

    text = str(text).strip()
    extra_rule = ""
    if target_lang in ("日语", "中文"):
        extra_rule = "中日互译时，汉字人名请保留汉字（或对应目标语标准汉字），切勿音译为片假名，也不要随意更改人名用字。"
    sys_prompt = (
        f"你是一个专业办公与技术文档翻译引擎，请将用户输入准确翻译成{target_lang}。"
        f"保持原意与原有序号格式，术语采用规范书面语。{extra_rule}"
        f"若原文包含换行符则保留对应换行；若原文为单行无换行，译文也必须保持单行，严禁自行拆行。"
        f"只输出最终译文，不要输出原文对照、箭头说明或引号。"
    )
    messages = [
        {"role": "system", "content": sys_prompt},
        {"role": "user", "content": text}
    ]
    try:
        req = urllib.request.Request(
            API_URL,
            data=json.dumps({"model": MODEL_NAME, "messages": messages, "temperature": 0.1,
                             "stream": False,
                             "chat_template_kwargs": {"enable_thinking": ENABLE_THINKING}}).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST"
        )
        with urllib.request.urlopen(req, timeout=REQUEST_TIMEOUT) as resp:
            result = json.loads(resp.read().decode("utf-8"))
        out = (result["choices"][0]["message"]["content"] or "").strip()
        # 防护1：模型把提示词混入译文 → 回退原文（否则污染写回内容）
        if any(mk in out for mk in _PROMPT_MARKERS):
            log(f"⚠ 模型输出夹杂提示词，已回退原文：{text[:25]}...")
            return text
        # 防护1.5：单行原文禁止模型擅自拆行或输出箭头对照
        out = _sanitize_single_line_translation(text, out)
        # 防护2：空输出或译文暴长（异常输出会撑爆 PDF 版排版、造成文本重叠）→ 回退原文
        if not out or len(out) > len(text) * 3 + 40:
            log(f"⚠ 模型输出异常（空/过长），已回退原文：{text[:25]}...")
            return text
        return out
    except Exception as e:
        log(f"翻译失败：{e}")
        return text

def qwen_translate_batch(text_list, target_lang="中文"):
    """批量翻译接口（线程池并发逐条）。
    说明：实测模型对"长批量 JSON"的项-内容对应不稳定（会漏项/整体错位，
    如忽略"(1/2)"导致后续译文前移），故改为并发单条翻译——逐条独立、绝无错位；
    靠并发控制总耗时（单条约 0.2~2 秒）。
    """
    if not text_list:
        return {}
    from concurrent.futures import ThreadPoolExecutor

    def _one(item):
        idx, text = item
        return idx, qwen_translate(text, target_lang)

    out = {}
    try:
        with ThreadPoolExecutor(max_workers=BATCH_CONCURRENCY) as ex:
            for idx, trans in ex.map(_one, text_list):
                out[idx] = trans
    except Exception as e:
        log("并发翻译异常，退回串行：", e)
        out = {idx: qwen_translate(text, target_lang) for idx, text in text_list}
    return out

# ==========================
# 通用翻译流程
# ==========================


def process_translations(unique_texts,text_to_id):
    """统一的翻译流程，返回 text -> translation 的映射（入参已过滤：text 均在缓存未命中）"""
    log(f"\n发现 {len(unique_texts)} 条唯一文本需要翻译（缓存未命中）")

    id_to_translation = {}
    # 页码/纯符号/纯数字类文本（如 "(1/2)"、"2009-1-1"）不送 LLM：
    # 模型会忽略或省略这类项，导致同批后续译文整体前移错位（已实测复现），直接原样保留
    symbol_re = re.compile(r'^[\s\d\W_]+$')
    # 两阶段：先收集批次，再统一发送（便于打印 [i/N] 进度）
    batch = []
    current_chars = 0
    batches = []
    singles = []
    for idx, text in enumerate(unique_texts):
        if symbol_re.match(text):
            id_to_translation[idx] = text
            continue
        if len(text) > SINGLE_TEXT_THRESHOLD:
            singles.append(idx)
            continue
        if current_chars + len(text) > MAX_BATCH_CHARS:
            batches.append(batch)
            batch = []
            current_chars = 0
        batch.append((idx, text))
        current_chars += len(text)
    if batch:
        batches.append(batch)

    total = len(batches) + len(singles)
    for i, b in enumerate(batches, 1):
        log(f"  [{i}/{total}] 发送批次: {len(b)} 条")
        result = qwen_translate_batch(b, TARGET_LANG)
        id_to_translation.update(result)
    for i, idx in enumerate(singles, len(batches) + 1):
        log(f"  [{i}/{total}] 长文本单独翻译 [{idx}]")
        id_to_translation[idx] = qwen_translate(unique_texts[idx], TARGET_LANG)

    return {text: id_to_translation.get(idx, text) for text, idx in text_to_id.items() if text in text_to_id}

# ==========================
# Excel 处理
# ==========================
def _iter_xls_shapes_com(shapes_com):
    """递归遍历 Excel 形状（含组合形状 GroupItems 嵌套，深度不限）"""
    for shp in shapes_com:
        try:
            if shp.Type == 6:  # msoGroup
                yield from _iter_xls_shapes_com(shp.GroupItems)
                continue
        except Exception:
            pass
        yield shp


def _shape_paragraphs(shp):
    """读取形状（文本框/艺术字）的段落文本，返回 [(段号, 原文)]。
    注：TextRange.Paragraphs 集合在 win32com 动态派发下不可用（"不支持集合"），
    故用 Text 整串按 \\r/\\v 拆分。"""
    try:
        tf2 = shp.TextFrame2
        if tf2.HasText:
            raw = tf2.TextRange.Text
            return [(i, p) for i, p in enumerate(raw.replace('\v', '\r').split('\r'), 1)]
    except Exception:
        pass
    try:
        tf = shp.TextFrame
        if tf.HasText:
            raw = tf.Characters().Text
            return [(i, p) for i, p in enumerate(raw.replace('\v', '\r').split('\r'), 1)]
    except Exception:
        pass
    return []


def _set_shape_paragraph(shp, idx, new_text):
    """写回形状文本的第 idx 段（整串拆分-替换-回写，保持段落结构）"""
    try:
        tf2 = shp.TextFrame2
        if tf2.HasText:
            tr = tf2.TextRange
            parts = tr.Text.replace('\v', '\r').split('\r')
            if 1 <= idx <= len(parts):
                parts[idx - 1] = new_text
                tr.Text = '\r'.join(parts)
            return True
    except Exception:
        pass
    try:
        tf = shp.TextFrame
        if tf.HasText:
            chars = tf.Characters()
            parts = chars.Text.replace('\v', '\r').split('\r')
            if 1 <= idx <= len(parts):
                parts[idx - 1] = new_text
                chars.Text = '\r'.join(parts)
            return True
    except Exception:
        pass
    return False


def process_excel(wb):

    all_cells = []
    shape_items = []
    unique_texts = []
    text_to_id = {}
    total_unique = 0

    for sheet in wb.sheets:

        log(f"扫描工作表:{sheet.name}")
        try:
            if sheet.api.ProtectContents:
                log(f"发现保护工作表:{sheet.name}")

                try:
                    sheet.api.Unprotect()
                    log(f"已解除保护:{sheet.name}")

                except Exception:
                    log(f"无法解除保护:{sheet.name}，可能需要密码")
                    continue

        except Exception:
            pass

        # 形状文本框（含组合嵌套）：与单元格一起收集、统一翻译
        try:
            for shp in _iter_xls_shapes_com(sheet.api.Shapes):
                for pi, raw in _shape_paragraphs(shp):
                    text = raw.replace('\r', '').replace('\v', '').strip()
                    if not text or text.startswith('='):
                        continue
                    shape_items.append((shp, pi, text))
                    if text not in text_to_id:
                        total_unique += 1
                        if text not in cache:
                            idx = len(unique_texts)
                            text_to_id[text] = idx
                            unique_texts.append(text)
        except Exception:
            pass

        used_range = sheet.used_range
        values = used_range.value

        if values is None or len(values)==0:
            log(f"{sheet.name}: 无有效数据")
            continue

        if not isinstance(values, list):
            values = [[values]]

        elif values and not isinstance(values[0], list):

            values = [
                [v]
                for v in values
            ]


        rows = len(values)
        cols = len(values[0]) if rows else 0

        log(f"{sheet.name}翻译范围: {rows}行 {cols}列")

        for r in range(rows):
            for c in range(cols):

                value = values[r][c]
                if not isinstance(value,str):
                    continue

                text=value.strip()

                if (not text or text.startswith("=")):
                    continue

                address = used_range[r,c].address

                all_cells.append((sheet,address,text))

                if (
                    text not in text_to_id
                ):
                    total_unique += 1
                    if text not in cache:
                        idx=len(unique_texts)
                        text_to_id[text]=idx
                        unique_texts.append(text)

    log(f"发现{len(unique_texts)}条Excel文本（缓存未命中）")
    log(f"  Excel文本总数：{total_unique}, Cache命中：{total_unique - len(unique_texts)}")

    translation_map = process_translations(unique_texts, text_to_id)

    for sheet,address,orig in all_cells:

        # 先查本次翻译结果；未命中则查全局缓存（已缓存文本也要写回）
        if orig in translation_map:
            new_text = translation_map[orig]
        else:
            new_text = cache.get(orig, orig)

        if new_text != orig:
            sheet.range(address).value = new_text

    # 写回形状文本框译文（按段落替换，保持段落结构）
    for shp, pi, orig in shape_items:
        if orig in translation_map:
            new_text = translation_map[orig]
        else:
            new_text = cache.get(orig, orig)
        if new_text != orig:
            try:
                _set_shape_paragraph(shp, pi, new_text)
            except Exception:
                pass

    return translation_map

# ==========================
# Docx 处理
# ==========================
def _convert_legacy_office(path):
    """旧格式(.doc/.ppt) → 临时新格式(.docx/.pptx)，使用 Office COM 转换。
    失败抛异常（调用方捕获并提示原因）；成功返回临时文件路径（调用方负责删除）。
    纯 Python 无可靠库可转换旧二进制 Office 格式，故采用 COM（本机需装 Office）。"""
    import tempfile
    import win32com.client

    ext = os.path.splitext(path)[1].lower()
    fd, tmp = tempfile.mkstemp(suffix='.docx' if ext == '.doc' else '.pptx')
    os.close(fd)
    os.remove(tmp)  # COM SaveAs 要求目标文件不存在

    if ext == '.doc':
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        try:
            d = word.Documents.Open(os.path.abspath(path), ReadOnly=True)
            d.SaveAs2(os.path.abspath(tmp), FileFormat=16)  # 16 = wdFormatXMLDocument(.docx)
            d.Close(False)
        finally:
            word.Quit()
    elif ext == '.ppt':
        ppt = win32com.client.DispatchEx("PowerPoint.Application")
        try:
            try:
                ppt.DisplayAlerts = 1  # ppAlertsNone：抑制"是否替换"弹窗
            except Exception:
                pass
            p = ppt.Presentations.Open(os.path.abspath(path), ReadOnly=True, WithWindow=False)
            p.SaveAs(os.path.abspath(tmp), 24)  # 24 = ppSaveAsOpenXMLPresentation(.pptx)
            p.Close()
        finally:
            ppt.Quit()
    else:
        raise ValueError("不支持的旧格式: %s" % ext)

    if not os.path.exists(tmp):
        raise RuntimeError("Office 转换未生成输出文件")
    return tmp


def extract_texts_from_docx(doc):

    paragraphs_to_translate = []
    unique_texts = []
    text_to_id = {}
    total_unique = 0

    def add_paragraph(para):

        nonlocal total_unique

        text = para.text.strip()

        if not text: return
        if text.startswith("="): return

        paragraphs_to_translate.append((para,text))

        if text not in text_to_id:
            total_unique += 1
            if text not in cache:
                idx=len(unique_texts)
                text_to_id[text]=idx
                unique_texts.append(text)

    for para in doc.paragraphs:
        add_paragraph(para)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    add_paragraph(para)

    # 文本框（含文本框套文本框、嵌套表格，深度不限）：
    # 收集所有 w:txbxContent，段落归属"最近的"txbxContent（嵌套时不重复处理）
    from docx.oxml.ns import qn as _qn
    from docx.text.paragraph import Paragraph as _DxParagraph
    try:
        for txbx in doc.element.body.iter(_qn('w:txbxContent')):
            for p_elm in txbx.iter(_qn('w:p')):
                anc = p_elm.getparent()
                nearest = None
                while anc is not None:
                    if anc.tag == _qn('w:txbxContent'):
                        nearest = anc
                        break
                    anc = anc.getparent()
                if nearest is not txbx:
                    continue
                try:
                    add_paragraph(_DxParagraph(p_elm, doc))
                except Exception:
                    continue
    except Exception:
        pass

    log(f"  Word文本总数：{total_unique}, Cache命中：{total_unique - len(unique_texts)}, 需要翻译：{len(unique_texts)}")

    return (
        paragraphs_to_translate,
        unique_texts,
        text_to_id
    )

def apply_translations_to_docx(paragraphs_to_translate, translation_map):
    for para, orig_text in paragraphs_to_translate:
        # 先查本次翻译结果；未命中则查全局缓存（extract 阶段跳过的"已缓存文本"也要写回）
        if orig_text in translation_map:
            translated = translation_map[orig_text]
        else:
            translated = cache.get(orig_text, orig_text)
        if translated == orig_text:
            continue
        if para.runs:
            para.runs[0].text = translated
            for run in para.runs[1:]:
                run.text = ""
        else:
            para.text = translated

# ==========================
# Pptx 处理
# ==========================
def extract_texts_from_pptx(prs):
    paragraphs_to_translate = []
    unique_texts = []
    text_to_id = {}
    total_unique = 0

    def iter_shapes(shapes):
        for shape in shapes:
            if shape.shape_type == 6:
                yield from iter_shapes(shape.shapes)
            else:
                yield shape

    for slide in prs.slides:
        for shape in iter_shapes(slide.shapes):

            if shape.shape_type == 19:

                for row in shape.table.rows:
                    for cell in row.cells:
                        for para in cell.text_frame.paragraphs:

                            text = para.text.strip()

                            if text and not text.startswith('='):

                                paragraphs_to_translate.append((para, text))

                                if text not in text_to_id:
                                    total_unique += 1
                                    if text not in cache:
                                        idx = len(unique_texts)
                                        text_to_id[text] = idx
                                        unique_texts.append(text)

            elif shape.has_text_frame:
                for para in shape.text_frame.paragraphs:
                    text = para.text.strip()
                    if text and not text.startswith('='):
                        paragraphs_to_translate.append((para, text))
                        if text not in text_to_id:
                            total_unique += 1
                            if text not in cache:
                                idx = len(unique_texts)
                                text_to_id[text] = idx
                                unique_texts.append(text)

    log(f"  PPT文本总数：{total_unique}, Cache命中：{total_unique - len(unique_texts)}, 需要翻译：{len(unique_texts)}")
    return paragraphs_to_translate, unique_texts, text_to_id

def apply_translations_to_pptx(paragraphs_to_translate, translation_map):

    def replace_paragraph_text_preserve_style(paragraph, text):

        runs = paragraph.runs

        if not runs:
            paragraph.text = text
            return

        runs[0].text = text

        for run in runs[1:]:
            run.text = ""

    for para, orig_text in paragraphs_to_translate:

        # 先查本次翻译结果；未命中则查全局缓存（已缓存文本也要写回）
        if orig_text in translation_map:
            translated = translation_map[orig_text]
        else:
            translated = cache.get(orig_text, orig_text)

        if translated == orig_text:
            continue

        replace_paragraph_text_preserve_style(para,translated)

# ==========================
# PDF处理（v13：单元格级合并 —— 同一单元格的自动换行行合并为完整文本翻译）
# ==========================

def _is_sentence_end(text):
    """判断行文本是否以句末标点结尾（用于识别单元格的最后一行）"""
    return text.endswith(('。', '！', '？', '；', '…', '”', '"'))


def extract_texts_from_pdf(pdf):
    """
    提取PDF文本：
    1. 以block/line为单位合并span为"行"
    2. 将同一单元格内垂直相邻的自动换行行合并为"组"（完整文本送LLM）
    返回 (groups, unique_texts, text_to_id)
    """
    lines_to_translate = []
    unique_texts = []
    text_to_id = {}

    for page_index, page in enumerate(pdf):
        data = page.get_text("dict")
        # 带 /Rotate 的页面：get_text 返回"未旋转"坐标，而分组/写回/图片检测统一用
        # "视觉坐标"（旋转后）。先把所有坐标映射到视觉空间（rotation_matrix），
        # 否则旋转页会文本组碎片化、写回文本被旋转 90°（纵向排列）——见 261009 案例。
        _rot_m = page.rotation_matrix if page.rotation else None
        block_order = 0

        for block in data["blocks"]:
            if "lines" not in block:
                continue

            for line in block["lines"]:
                span_texts = []
                span_bboxes = []
                max_fontsize = 0
                max_flags = 0
                font = ""
                origin = None
                text_color = None

                for span in line["spans"]:
                    text = span["text"]
                    stripped = text.strip()
                    if not stripped:
                        continue
                    span_texts.append(text)
                    _bbox = fitz.Rect(span["bbox"])
                    span_bboxes.append(_bbox * _rot_m if _rot_m else _bbox)
                    max_fontsize = max(max_fontsize, span["size"])
                    max_flags |= span.get("flags", 0)
                    if not font:
                        font = span.get("font", "")
                    if origin is None and "origin" in span:
                        _org = fitz.Point(span["origin"])
                        origin = _org * _rot_m if _rot_m else _org
                    c = span.get("color")
                    if c is not None and text_color is None:
                        text_color = c

                # 如果span没有origin字段，从bbox估算基线位置
                if origin is None and span_bboxes:
                    first_bbox = span_bboxes[0]
                    origin = fitz.Point(first_bbox.x0, first_bbox.y1 - 2)

                if not span_texts:
                    continue

                full_text = span_texts[0]
                for i in range(1, len(span_texts)):
                    gap = span_bboxes[i].x0 - span_bboxes[i-1].x1
                    if gap > max_fontsize * 0.3:
                        full_text += " "
                    full_text += span_texts[i]

                full_text = full_text.strip()
                if not full_text or full_text.startswith("="):
                    continue

                min_x = min(b.x0 for b in span_bboxes)
                min_y = min(b.y0 for b in span_bboxes)
                max_x = max(b.x1 for b in span_bboxes)
                max_y = max(b.y1 for b in span_bboxes)

                lines_to_translate.append({
                    "page": page_index,
                    "rect": fitz.Rect(min_x, min_y, max_x, max_y),
                    "text": full_text,
                    "fontsize": max_fontsize if max_fontsize > 0 else 10,
                    "font": font,
                    "origin": origin,
                    "flags": max_flags,
                    "color": text_color,
                    "block_order": block_order,
                })

            block_order += 1

    # 将行合并为"单元格组"（优先用表格检测，失败时用启发式）
    groups = _group_lines_into_cells(lines_to_translate, pdf)

    # 照片区拆组：含"行与图片相交"的组（照片上的标注文字，常被find_tables合并成大组）
    # 逐行拆成独立组——每行独立翻译/写回原位，避免"组译文行数<组行数"导致后半行原文残留
    # 样式分块拆组：组内行样式突变（字号/颜色/粗体不同——如 小标题+正文 混在一格）
    # 按连续样式段拆开，标题与正文各自成组（更精确翻译+样式继承）
    page_images = {}
    for p in pdf:
        img_rects = []
        _p_rot = p.rotation_matrix if p.rotation else None
        for im in p.get_images(full=True):
            _irs = p.get_image_rects(im[0])
            img_rects.extend([r * _p_rot for r in _irs] if _p_rot else _irs)
        page_images[p.number] = img_rects

    def _row_on_image(pg, r):
        for img in page_images.get(pg, []):
            if (r.x0 < img.x1 and r.x1 > img.x0 and
                    r.y0 < img.y1 and r.y1 > img.y0):
                return True
        return False

    def _row_style(row):
        """行的样式签名：字号/颜色/粗体"""
        fs = row.get("fontsize") or 0
        c = row.get("color")
        bold = (row.get("flags", 0) or 0) & 16
        return (round(fs, 1), c, bold)

    def _make_ng(g, row):
        """按行复制组（行级样式已继承）"""
        ng = dict(g)
        ng["rows"] = [row]
        ng["rect"] = row["rect"]
        ng["text"] = row["text"]
        ng["fontsize"] = row.get("fontsize", g.get("fontsize", 10))
        ng["origin"] = row.get("origin")
        ng["color"] = row.get("color", g.get("color"))
        ng["flags"] = row.get("flags", g.get("flags", 0))
        return ng

    def make_style_ng(g, block):
        """按连续样式块复制组：组rect=块合并区、样式=块首行样式"""
        if not block:
            return None
        ng = dict(g)
        ng["rows"] = block
        min_x = min(r["rect"].x0 for r in block)
        min_y = min(r["rect"].y0 for r in block)
        max_x = max(r["rect"].x1 for r in block)
        max_y = max(r["rect"].y1 for r in block)
        ng["rect"] = fitz.Rect(min_x, min_y, max_x, max_y)
        ng["text"] = "\n".join(r["text"] for r in block)
        head = block[0]
        ng["fontsize"] = head.get("fontsize", g.get("fontsize", 10))
        ng["origin"] = head.get("origin")
        ng["color"] = head.get("color", g.get("color"))
        ng["flags"] = head.get("flags", g.get("flags", 0))
        return ng

    split_groups = []
    for g in groups:
        has_image_row = any(_row_on_image(g["page"], row["rect"]) for row in g["rows"])
        if not has_image_row:
            # 样式分块：相邻行样式签名不同则切开（标题与正文分离）
            blocks = []
            cur = []
            for row in g["rows"]:
                if cur and _row_style(row) != _row_style(cur[-1]):
                    blocks.append(cur)
                    cur = []
                cur.append(row)
            if cur:
                blocks.append(cur)
            if len(blocks) <= 1:
                split_groups.append(g)
            else:
                for block in blocks:
                    ng = make_style_ng(g, block)
                    if ng is not None:
                        split_groups.append(ng)
            continue
        # 逐行独立成组（继承组的字号/颜色/粗体等元数据）
        for row in g["rows"]:
            split_groups.append(_make_ng(g, row))
    groups = split_groups

    for group in groups:
        group_text = group["text"]
        if group_text not in text_to_id:
            idx = len(unique_texts)
            text_to_id[group_text] = idx
            unique_texts.append(group_text)
        else:
            idx = text_to_id[group_text]
        group["id"] = idx

    log(f"PDF发现{len(unique_texts)}条唯一文本（{len(groups)}个文本组，{len(lines_to_translate)}行）")
    return groups, unique_texts, text_to_id


def _group_lines_into_cells(lines, pdf):
    """
    将行分组为"单元格组"：
    1. 优先使用 page.find_tables() 检测表格单元格边界，行按中心点归属单元格
    2. 无表格或检测失败时，fallback 启发式（跨列行独立 + 列内gap/句号判断）
    """
    CROSS_RATIO = 0.4
    GAP_COEF = 1.5
    COL_TOL = 40
    page_width = max(p.rect.width for p in pdf) if pdf else 595.3

    pages = {}
    for it in lines:
        pages.setdefault(it["page"], []).append(it)

    groups = []
    for page_id in sorted(pages.keys()):
        page_lines = pages[page_id]
        cell_rects = []
        table_ok = False

        # 尝试表格检测（坐标同样在"未旋转"空间 → 转视觉坐标与行坐标一致）
        try:
            _tpage = pdf[page_id]
            _trot = _tpage.rotation_matrix if _tpage.rotation else None
            tables = _tpage.find_tables()
            if tables and tables.tables:
                for t in tables.tables:
                    for c in t.cells:
                        _cr = fitz.Rect(c)
                        cell_rects.append(_cr * _trot if _trot else _cr)
                table_ok = len(cell_rects) > 0
        except Exception:
            table_ok = False

        if table_ok:
            # 行 → 单元格归属（按行中心点）
            for it in page_lines:
                cx = (it["rect"].x0 + it["rect"].x1) / 2
                cy = (it["rect"].y0 + it["rect"].y1) / 2
                it["cell"] = None
                it["cell_rect"] = None
                for ri, cr in enumerate(cell_rects):
                    if cr.x0 <= cx <= cr.x1 and cr.y0 <= cy <= cr.y1:
                        it["cell"] = ri
                        it["cell_rect"] = cr
                        break

            # 同一单元格的行合并；表格外的行独立
            cell_groups = {}
            for it in page_lines:
                key = it["cell"]
                if key is None:
                    cell_groups.setdefault(("free", id(it)), [it])
                else:
                    cell_groups.setdefault(("cell", key), []).append(it)
            for key, cl in cell_groups.items():
                cl.sort(key=lambda it: (it["rect"].y0, it["rect"].x0))
                if key[0] == "cell":
                    groups.append(cl)
                else:
                    # 表格外的独立行，逐行成组
                    for it in cl:
                        groups.append([it])
        else:
            # fallback：启发式分组
            normal = []
            for it in page_lines:
                if it["rect"].width > page_width * CROSS_RATIO:
                    groups.append([it])
                else:
                    normal.append(it)
            if not normal:
                continue
            x0_vals = sorted(set(it["rect"].x0 for it in normal))
            col_map = {}
            col_id = 0
            last_x0 = None
            for x0 in x0_vals:
                if last_x0 is None or x0 - last_x0 > COL_TOL:
                    col_id += 1
                col_map[x0] = col_id
                last_x0 = x0
            col_lines = {}
            for it in normal:
                cid = col_map[it["rect"].x0]
                col_lines.setdefault(cid, []).append(it)
            for cid in sorted(col_lines.keys()):
                cl = sorted(col_lines[cid], key=lambda it: (it["rect"].y0, it["rect"].x0))
                current = [cl[0]]
                for it in cl[1:]:
                    prev = current[-1]
                    gap = it["rect"].y0 - prev["rect"].y1
                    size = max(it["fontsize"], prev["fontsize"])
                    near_size = abs(it["fontsize"] - prev["fontsize"]) < 2
                    small_gap = 0 <= gap <= size * GAP_COEF
                    prev_ends_sentence = _is_sentence_end(prev["text"])
                    if near_size and small_gap and not prev_ends_sentence:
                        current.append(it)
                    else:
                        groups.append(current)
                        current = [it]
                groups.append(current)

    # 构建组对象（合并"竖排短行"：同x0、相邻y、每行<=2字的行合并为一行，
    # 避免"序号"这类竖排词被行级拆翻时拆成"序"/"号"碎片）
    result = []
    for rows in groups:
        if not rows:
            continue
        rows = _merge_short_rows(rows)
        min_x = min(r["rect"].x0 for r in rows)
        min_y = min(r["rect"].y0 for r in rows)
        max_x = max(r["rect"].x1 for r in rows)
        max_y = max(r["rect"].y1 for r in rows)
        merged_text = "".join(r["text"] for r in rows)
        merged_text = merged_text.strip()
        if not merged_text:
            continue
        first = rows[0]
        result.append({
            "page": first["page"],
            "rect": fitz.Rect(min_x, min_y, max_x, max_y),
            "text": merged_text,
            "rows": rows,
            "fontsize": max(r["fontsize"] for r in rows),
            "font": first["font"],
            "origin": first["origin"],
            "flags": max(r.get("flags", 0) for r in rows),
            "color": first["color"],
            "block_order": first["block_order"],
            # 容器边界（表格单元格整格 rect）：供排版用整格宽度；涂白仍用文字 rect
            "container": first.get("cell_rect"),
        })

    return result


def _group_lines_to_paragraphs(lines):
    """按block_order分组：同一block内、字号接近的连续行属于同一段落。"""
    paragraphs = []
    current_para = []

    for item in lines:
        if not current_para:
            current_para = [item]
            continue

        prev = current_para[-1]
        same_block = item.get("block_order") == prev.get("block_order")
        same_x0 = abs(item["rect"].x0 - prev["rect"].x0) < 8
        near_size = abs(item["fontsize"] - prev["fontsize"]) < 2
        near_vert = item["rect"].y0 - prev["rect"].y1 < max(item["fontsize"], prev["fontsize"]) * 2.5

        if same_block and same_x0 and near_size and near_vert:
            current_para.append(item)
        else:
            paragraphs.append(current_para)
            current_para = [item]

    if current_para:
        paragraphs.append(current_para)

    return paragraphs


_FONT_OBJ_CACHE = {}


def _resolve_target_font(target_lang=None):
    """按目标语言解析本地 Windows 真实字体，避免内置 china-s 把英文/数字按全角宽排版。
    返回 (fontfile_or_None, pdf_font_alias, word_font_name, font_obj_or_None)。"""
    lang = (target_lang or TARGET_LANG or "").strip()
    fonts_dir = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
    if lang == "日语":
        cands = [
            ("YuGothM.ttc", "Yu Gothic"),
            ("YuGothR.ttc", "Yu Gothic"),
            ("msgothic.ttc", "MS Gothic"),
            ("msmincho.ttc", "MS Mincho"),
            ("msyh.ttc", "Microsoft YaHei"),
        ]
    elif lang == "韩语":
        cands = [
            ("malgun.ttf", "Malgun Gothic"),
            ("msyh.ttc", "Microsoft YaHei"),
        ]
    elif lang == "泰语":
        cands = [
            ("LeelawUI.ttf", "Leelawadee UI"),
            ("tahoma.ttf", "Tahoma"),
            ("msyh.ttc", "Microsoft YaHei"),
        ]
    else:
        cands = [
            ("msyh.ttc", "Microsoft YaHei"),
            ("simhei.ttf", "SimHei"),
            ("simsun.ttc", "SimSun"),
        ]
    for fname, wname in cands:
        fp = os.path.join(fonts_dir, fname)
        if os.path.exists(fp):
            fobj = _FONT_OBJ_CACHE.get(fp)
            if fobj is None:
                try:
                    fobj = fitz.Font(fontfile=fp)
                    _FONT_OBJ_CACHE[fp] = fobj
                except Exception:
                    continue
            return fp, "f_cjk", wname, fobj
    return None, "china-s", "Microsoft YaHei", None


def _measure_text_width(text, fontsize, fontname="china-s", font_obj=None):
    """精确测量文本宽度：优先使用真实字体对象 font_obj.text_length；
    避免把自定义别名传给 fitz.get_text_length 引发 ValueError。"""
    if not text:
        return 0.0
    if font_obj is not None:
        try:
            return font_obj.text_length(text, fontsize=fontsize)
        except Exception:
            pass
    if fontname not in ("china-s", "helv", "tiro", "cour"):
        _, _, _, fobj = _resolve_target_font()
        if fobj is not None:
            try:
                return fobj.text_length(text, fontsize=fontsize)
            except Exception:
                pass
        fontname = "china-s"
    return fitz.get_text_length(text, fontname=fontname, fontsize=fontsize)


def _wrap_text(text, fontname, fontsize, max_width, font_obj=None):
    """按最大宽度将文本拆成多行（保留显式换行，段落内逐字符拆分，适用于CJK与混排）"""
    segments = text.splitlines() if text else [""]
    if not segments:
        return [""]
    lines = []
    for seg in segments:
        if not seg:
            lines.append("")
            continue
        current = ""
        for ch in seg:
            test = current + ch
            if _measure_text_width(test, fontsize, fontname, font_obj) <= max_width or not current:
                current = test
            else:
                lines.append(current)
                current = ch
        if current:
            lines.append(current)
    return lines if lines else [""]


def _cover_rect_pad(r):
    """统一涂白矩形参数：横扩0.5pt、纵内缩0.25pt——
    贴近文字笔画、不碰表格线（PDF版本 draw_rect 与 背景版本 像素替换共用同一套）。"""
    return (r.x0 - 0.5, r.y0 + 0.25, r.x1 + 0.5, r.y1 - 0.25)


def _merge_short_rows(rows):
    """合并"竖排短行"：同x0（差<3pt）、相邻y（间距<2.5倍字号）、每行<=2字的行合并为一行，
    避免"序号"这类竖排词被拆成"序"/"号"片段（词碎片导致翻译抖动+段映射错位）。"""
    merged = []
    i = 0
    while i < len(rows):
        r = rows[i]
        if len(r["text"].strip()) <= 2 and i + 1 < len(rows):
            nxt = rows[i + 1]
            if (len(nxt["text"].strip()) <= 2
                    and abs(nxt["rect"].x0 - r["rect"].x0) < 3
                    and 0 < nxt["rect"].y0 - r["rect"].y1 < max(r["fontsize"] or 10, nxt["fontsize"] or 10) * 2.5):
                nr = dict(r)
                nr["text"] = r["text"].strip() + nxt["text"].strip()
                nr["rect"] = fitz.Rect(r["rect"].x0, r["rect"].y0, max(r["rect"].x1, nxt["rect"].x1), nxt["rect"].y1)
                merged.append(nr)
                i += 2
                continue
        merged.append(r)
        i += 1
    return merged


def _build_col_map(groups, page_width, cross_ratio=0.4):
    """列聚类：按组 rect.x0 聚类（15pt 阈值），返回 (col_map, col_max_right)。
    阈值必须够小以区分相邻列（序号列/证据名称列），否则 box 错乱写越界。"""
    normal = [g for g in groups if g["rect"].width <= page_width * cross_ratio]
    x0_vals = sorted(set(g["rect"].x0 for g in normal))
    col_map = {}
    col_id = 0
    last_x0 = None
    for x0 in x0_vals:
        if last_x0 is None or x0 - last_x0 > 15:
            col_id += 1
        col_map[x0] = col_id
        last_x0 = x0
    col_max_right = {}
    for g in normal:
        cid = col_map[g["rect"].x0]
        col_max_right[cid] = max(col_max_right.get(cid, 0), g["rect"].x1)
    return col_map, col_max_right


def _plan_group_layout(group, translated, page_width, col_map, col_max_right, fontname="china-s", cross_ratio=0.4, right_limit=None, font_obj=None, is_scanned=False):
    """计算一组翻译文本的布局计划：字号、拆行、每行写入坐标(x,y)与线宽。
    - x：按对应原文行 rect.x0 左对齐；超列盒右界则右对齐回截
    - y：每行用自己原文行的 origin.y（基线），合并大单元格(行间相距远)也不粘连；
      origin 缺失时用 rect.y0+fontsize 估算
    - 跳图：仅对"原文行不与图片相交"的行生效（照片上的标注行译文照写原位）
    返回 dict：{fontsize, lines, line_xy, line_w, box_x0, box_x1, rect, rows}
    """
    rect = group["rect"]
    fontsize = group["fontsize"]
    container = group.get("container")

    # box范围：扫描页有栅格单元格容器时直接锁定在单元格内；
    # 其余普通组从组起点延伸到列右边界（留2pt边距），跨列行用自身范围
    if is_scanned and container is not None:
        box_x0 = max(rect.x0, container.x0 + 1.0)
        box_x1 = min(container.x1 - 1.5, page_width)
        if box_x1 <= box_x0:
            box_x0 = rect.x0
            box_x1 = rect.x1
    elif rect.width > page_width * cross_ratio:
        box_x0 = rect.x0
        box_x1 = rect.x1
    else:
        cid = col_map.get(rect.x0, 1)
        box_x0 = rect.x0
        # box 右界：
        # - 容器边界可用时用整格宽（表格单元格）
        # - 否则：若同 y 带右侧紧邻有其它组（right_limit）→ 严格止于其左侧 2pt（防重叠，如 TBM 案例）
        #         若右侧空旷 → 放宽到列右界（标题/独立行可充分利用空间，不再被压窄）
        if container is not None and container.width > rect.width:
            box_x1 = min(col_max_right.get(cid, rect.x1) - 2, page_width, container.x1 - 1)
        elif right_limit is not None:
            box_x1 = min(col_max_right.get(cid, rect.x1) - 2, page_width, right_limit - 2)
        else:
            # 右侧空旷：扫描页自由正文放宽到页右缘，避免窄引导句被列宽压成多行撞下方宽行
            if is_scanned and container is None:
                box_x1 = min(max(col_max_right.get(cid, rect.x1), page_width * 0.88, rect.x1 + 12) - 2, page_width - 20)
            else:
                box_x1 = min(max(col_max_right.get(cid, rect.x1), rect.x1 + 8) - 2, page_width)
        if box_x1 <= box_x0:
            box_x1 = rect.x1
    box_w = box_x1 - box_x0
    if box_w <= 0:
        box_w = rect.width

    # 可用高度与字号选择
    first = group["rows"][0] if group["rows"] else None
    o0 = first.get("origin") if first else None
    max_y0 = group.get("max_y", rect.y1 + fontsize * 3)
    if is_scanned:
        # 扫描页从组顶 rect.y0 到下方阻挡线 max_y0 计算真实可用总高，
        # 避免从首行基线 base_y 算起后再扣一次 fs*1.3 导致紧凑单行全被误压到 5pt
        avail_h = max(max_y0 - rect.y0 - 0.4, 5.5)
        fs_single = None
        if "\n" not in translated:
            fs = fontsize
            while fs >= 6.0:
                tw = _measure_text_width(translated, fs, fontname, font_obj)
                if tw <= box_w and fs * 1.05 <= avail_h:
                    fs_single = fs
                    break
                fs -= 0.5
        fs_multi = None
        lines_multi = []
        fs = fontsize
        while fs >= 5:
            lines_multi_t = _wrap_text(translated, fontname, fs, box_w, font_obj=font_obj)
            n_lines = len(lines_multi_t)
            if fs * 1.08 + (n_lines - 1) * fs * 1.22 <= avail_h:
                fs_multi = fs
                lines_multi = lines_multi_t
                break
            fs -= 0.5
        if fs_single is not None:
            fontsize = fs_single
            lines = [translated]
        elif fs_multi is not None:
            fontsize = fs_multi
            lines = lines_multi
        else:
            fontsize = 5
            tw = _measure_text_width(translated, fontsize, fontname, font_obj)
            if tw <= box_w and "\n" not in translated:
                lines = [translated]
            else:
                lines = _wrap_text(translated, fontname, fontsize, box_w, font_obj=font_obj)
            max_lines = max(1, int((avail_h - fontsize * 1.05) / (fontsize * 1.22)) + 1)
            if len(lines) > max_lines:
                lines = lines[:max_lines]
                if lines and not lines[-1].endswith("…"):
                    lines[-1] = lines[-1] + "…"
        base_y = o0.y if (o0 is not None and hasattr(o0, "y")) else (rect.y0 + fontsize * 0.86)
        line_step = fontsize * 1.22
    else:
        if o0 is not None and hasattr(o0, "y"):
            base_y = o0.y
        else:
            base_y = rect.y0 + fontsize
        max_h = max_y0 - base_y - 2
        if max_h < rect.height:
            max_h = rect.height

        # 字号（单行优先 ≥7pt；否则多行）
        fs_single = None
        if "\n" not in translated:
            fs = fontsize
            while fs >= 5:
                tw = _measure_text_width(translated, fs, fontname, font_obj)
                if tw <= box_w and fs * 1.3 <= max_h:
                    fs_single = fs
                    break
                fs -= 0.5

        fs_multi = None
        lines_multi = []
        fs = fontsize
        while fs >= 5:
            lines_multi_t = _wrap_text(translated, fontname, fs, box_w, font_obj=font_obj)
            # 真实行链总高：(n-1)*fs*1.25（行距）+ fs*1.3（末行字高）
            n_lines = len(lines_multi_t)
            if (n_lines - 1) * fs * 1.25 + fs * 1.3 <= max_h:
                fs_multi = fs
                lines_multi = lines_multi_t
                break
            fs -= 0.5

        if fs_single is not None and fs_single >= 7:
            fontsize = fs_single
            lines = [translated]
        elif fs_multi is not None:
            fontsize = fs_multi
            lines = lines_multi
        else:
            fontsize = 5
            tw = _measure_text_width(translated, fontsize, fontname, font_obj)
            if tw <= box_w and "\n" not in translated:
                lines = [translated]
            else:
                lines = _wrap_text(translated, fontname, fontsize, box_w, font_obj=font_obj)
            # 兜底：5pt 仍放不下（译文异常过长）→ 按可容纳行数截断，
            # 宁可少字也不与下方内容重叠（max_y 硬边界失效时最后一道防线）
            max_lines = int((max_h - fontsize * 1.3) / (fontsize * 1.25)) + 1
            if max_lines < 1:
                max_lines = 1
            if len(lines) > max_lines:
                lines = lines[:max_lines]
                if lines and not lines[-1].endswith("…"):
                    lines[-1] = lines[-1] + "…"
        line_step = fontsize * 1.25

    rows = group["rows"]
    line_xy = []
    line_w = []
    line_colors = []
    line_bold = []
    n = len(rows)
    # 连续行距模式（2.4 布局）：首行用原文基线（或组顶估算），
    # 之后逐行 line_step 均匀步进——避免"吸附碎片行 origin/x0"导致行距跳格、
    # 后半句偏右、超行溢出到下一格（照片区已按行拆组为单行组，不受影响）
    first = rows[0]
    base_x = box_x0 if (is_scanned and container is not None) else first["rect"].x0
    for i, line in enumerate(lines):
        wid = _measure_text_width(line, fontsize, fontname, font_obj)
        x = base_x
        if x + wid > box_x1:
            x = max(box_x1 - wid, base_x)
        y = base_y + i * line_step
        line_xy.append((x, y))
        line_w.append(wid)
        # 逐行样式：优先本行 span 的颜色/粗体，无则用组级
        c = first.get("color")
        if c is None:
            c = group.get("color")
        line_colors.append(c)
        fl = first.get("flags", 0)
        if fl is None:
            fl = group.get("flags", 0) or 0
        line_bold.append((fl & 16) != 0)

    return {"fontsize": fontsize, "lines": lines, "line_xy": line_xy,
            "line_w": line_w, "box_x0": box_x0, "box_x1": box_x1,
            "line_colors": line_colors, "line_bold": line_bold, "rows": rows}


def apply_translations_to_pdf(pdf, groups, translation_map, scanned=False, scanned_pages=None, skip_paint=False):
    """
    写回PDF（按"单元格组"处理，两阶段）：
    - 阶段1：全部涂白
    - 阶段2：每组翻译文本手动拆行后用 insert_text 写入（自动换行模拟原PDF）
    - 字号：渐进缩小直到行数×行高不超过组高+余量
    - scanned=True / scanned_pages=set：扫描底页（整页图）不当作"照片"，照常涂白写字
    - skip_paint=True：跳过涂白（配合 redaction 预处理：原文已被真删除，底色由原矢量保留）
    """

    def _is_scanned_page(pg):
        if scanned_pages is not None:
            return pg in scanned_pages
        return scanned

    fontfile, fontname, _wfont, font_obj = _resolve_target_font()
    # 目标字体为日语/韩语/泰语时，若某行混入未翻译的简体中文回退字，切换备用中文字体防止出现方框乱码
    _fb_fp, _fb_alias, _, _fb_obj = _resolve_target_font("中文")
    fb_fontfile = _fb_fp if (_fb_fp and _fb_fp != fontfile) else None
    fb_fontname = "f_fb"
    page_width = max(p.rect.width for p in pdf) if pdf else 595.3
    CROSS_RATIO = 0.4

    # 列聚类（排除跨列行）用于限制box宽度。
    # 注意：阈值必须够小（15pt）以区分"序号列"和"证据名称列"等相邻列，
    # 否则列被合并后 box 起点/终点会错乱，导致文字越界到邻列
    col_map, col_max_right = _build_col_map(groups, page_width, CROSS_RATIO)

    # 每页图片矩形（用于涂白和写字时避开图片，防止图片被遮挡；
    # 扫描版时整页图不当作"照片"，行标记为可涂白）
    page_fullimage = {}
    page_images = {}
    for p in pdf:
        area = p.rect.width * p.rect.height
        full = False
        imgs = []
        _p_rot = p.rotation_matrix if p.rotation else None
        for im in p.get_images(full=True):
            for r in p.get_image_rects(im[0]):
                if _p_rot:
                    r = r * _p_rot
                imgs.append(r)
                if area > 0 and (r.width * r.height) > area * 0.6:
                    full = True
        page_images[p.number] = imgs
        page_fullimage[p.number] = full

    import io
    from PIL import Image
    import numpy as np

    # 每页渲染2倍像素图（"底色克隆"采样：行内下缘条带众数，主导底色判定）
    page_pixs = {}
    for p in pdf:
        pm = p.get_pixmap(matrix=fitz.Matrix(2, 2), colorspace=fitz.csRGB)
        page_pixs[p.number] = pm

    # 扫描页移除原有 Tr=3 隐藏乱码文字层（不动底图像素，避免复制文本或检索串入乱码）
    # 注意旋转页 add_redact_annot 使用未旋转 mediabox 坐标，必须经 derotation_matrix 转换
    for p in pdf:
        if _is_scanned_page(p.number) and len(p.get_text().strip()) > 0:
            try:
                _red_r = p.rect * p.derotation_matrix if p.rotation else p.rect
                p.add_redact_annot(_red_r, fill=False)
                p.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE,
                                   graphics=fitz.PDF_REDACT_LINE_ART_NONE)
            except Exception:
                pass

    def sample_bg_color(pm, rect, zoom=2.0):
        """行主体带采样：rect 内部条带（y0+1.5pt~y1-1.5pt）像素众数（排除近黑文字/线），
        避免旧"下缘条带"扫入下一格底纹（如 7年6个月/静电5个月 紫格文字贴下格黄底）；
        主体带无效时退回上缘带（y0-0.3~y0+1.5pt）；颜色量化为24档聚众数，倾向白时返回白。"""
        try:
            img = Image.frombytes("RGB", (pm.width, pm.height), pm.samples)

            def _band(y0pt, y1pt):
                x0 = max(int(rect.x0 * zoom) - 6, 0)
                x1 = min(int(rect.x1 * zoom) + 6, pm.width)
                y0 = int(y0pt * zoom)
                y1 = int(y1pt * zoom)
                if y0 < 0 or y1 > pm.height or y1 <= y0 or x1 <= x0:
                    return None
                arr = np.asarray(img.crop((x0, y0, x1, y1))).astype(np.int32)
                quant = arr // 24 * 24
                colors, counts = np.unique(quant.reshape(-1, 3), axis=0, return_counts=True)
                order = counts.argsort()[::-1]
                for idx in order:
                    r_, g_, b_ = colors[idx]
                    if r_ + g_ + b_ < 150:
                        continue
                    top = colors[idx]
                    n_top = counts[idx]
                    if n_top > counts.sum() * 0.25:
                        mask = (quant == top).all(axis=2)
                        avg = arr[mask].mean(axis=0)
                        return tuple(float(v) / 255.0 for v in avg)
                return None

            main = _band(rect.y0 + 1.5, rect.y1 - 1.5)
            if main is not None:
                return main
            fallback = _band(rect.y0 - 0.3, rect.y0 + 1.5)
            if fallback is not None:
                return fallback
            return (1, 1, 1)
        except Exception:
            return (1, 1, 1)

    # ========== 计算每组可用高度（max_y）——供布局计划用 ==========
    # - 普通组：同页同列下一组的顶部
    # - 跨列行组：同页任意列的下一个组的顶部（跨列行占满宽度，下方任何组都算相邻）
    col_groups = {}
    free_groups = []
    for group in groups:
        if group["rect"].width > page_width * CROSS_RATIO:
            free_groups.append(group)
        else:
            cid = col_map.get(group["rect"].x0, 1)
            col_groups.setdefault((group["page"], cid), []).append(group)

    for key, gl in col_groups.items():
        gl.sort(key=lambda g: g["rect"].y0)
        page_h = pdf[gl[0]["page"]].rect.height if pdf else 842
        for i, g in enumerate(gl):
            if i + 1 < len(gl):
                g["max_y"] = gl[i + 1]["rect"].y0  # 同列下一组顶部
            else:
                g["max_y"] = page_h - 10

    for page_id in sorted(set(g["page"] for g in free_groups)):
        fg = [g for g in free_groups if g["page"] == page_id]
        fg.sort(key=lambda g: g["rect"].y0)
        page_h = pdf[page_id].rect.height if pdf else 842
        all_y = sorted(g["rect"].y0 for g in groups if g["page"] == page_id)
        for i, g in enumerate(fg):
            nxt = [y for y in all_y if y > g["rect"].y0 + 1]
            g["max_y"] = min(nxt) if nxt else page_h - 10

    # 同页水平重叠几何防撞（消灭窄行撞下方宽行、大格内不同缩进行互撞）
    by_pg_all = {}
    for g in groups:
        by_pg_all.setdefault(g["page"], []).append(g)
    for _pg, pg_gs in by_pg_all.items():
        _sc_pg = _is_scanned_page(_pg)
        for g in pg_gs:
            gr = g["rect"]
            gx0 = gr.x0
            if _sc_pg and g.get("container") is not None:
                gx1 = g["container"].x1 - 1.5
            elif gr.width > page_width * CROSS_RATIO:
                gx1 = gr.x1
            else:
                gx1 = max(gr.x1, col_max_right.get(col_map.get(gx0, 1), gr.x1))
            for g2 in pg_gs:
                if g2 is g:
                    continue
                r2 = g2["rect"]
                if r2.y0 <= gr.y0 + 3:
                    continue
                if min(gx1, r2.x1) - max(gx0, r2.x0) > 8:
                    if r2.y0 < g["max_y"]:
                        g["max_y"] = r2.y0

    # 扫描页表格单元格硬底界：防止字高异常或行跨格导致译文冲出表格底线
    for g in groups:
        if _is_scanned_page(g["page"]) and g.get("container") is not None:
            g["max_y"] = min(g["max_y"], g["container"].y1 + 1.5)

    # ========== 阶段1：全部涂白 ==========
    # 思路：先计算每组布局计划（字号/拆行/每行写入坐标），按"行原文区±1pt ∪ 行译文区"
    # 精确涂白——不再整列盒子全宽（避免盖邻格/照片上的超长色块）。
    # - 与图片相交的行（照片上的标注）：白色涂白（标注框通常白底）
    # - 其余行：底色 = 行内下缘条带像素众数（紫/粉/黄/白自适配，白格内嵌紫带也能取白）
    # 注：页面带 /Rotate（如扫描件 rotation=270）时，所有提取/渲染坐标均为"视觉坐标"，
    # 而 draw_rect/insert_text 用"未旋转页面坐标"——统一经 derotation_matrix 变换。

    def _vis_pt(page, x, y):
        if page.rotation:
            return fitz.Point(x, y) * page.derotation_matrix
        return fitz.Point(x, y)

    def _vis_rect(page, rect):
        if page.rotation:
            return rect * page.derotation_matrix
        return rect

    # 每组的"右邻组 x0"（同页、y 带重叠、x0 在右侧最近者）：
    # 有右邻 → box 严格止于其左侧（防重叠）；无右邻 → 可放宽到列右界（标题/独立行）
    right_neighbor = {}
    by_page = {}
    for g in groups:
        by_page.setdefault(g["page"], []).append(g)
    for _pg, gs in by_page.items():
        gs_sorted = sorted(gs, key=lambda x: x["rect"].x0)
        for i, g in enumerate(gs_sorted):
            r = g["rect"]
            nb = None
            for j in range(i + 1, len(gs_sorted)):
                r2 = gs_sorted[j]["rect"]
                ov_y = min(r.y1, r2.y1) - max(r.y0, r2.y0)
                # 必须有实质纵向重叠且在当前组右侧，避免擦边几 pt 就把宽度拦腰砍半
                if r2.x0 >= r.x1 - 4 and ov_y > min(r.height, r2.height) * 0.35:
                    nb = r2.x0
                    break
            right_neighbor[id(g)] = nb

    plans = {}
    for gi, group in enumerate(groups):
        translated = translation_map.get(group["text"], group["text"])
        if translated == group["text"]:
            continue

        pg = group["page"]
        page = pdf[pg]
        pm = page_pixs.get(pg)
        plan = _plan_group_layout(group, translated, page_width, col_map, col_max_right, fontname,
                                  right_limit=right_neighbor.get(id(group)), font_obj=font_obj,
                                  is_scanned=_is_scanned_page(pg))
        plans[gi] = plan

        fs = plan["fontsize"]
        lines = plan["lines"]
        rows = group["rows"]

        if skip_paint:
            continue  # redaction 预处理版：原文已被真删除，无需涂白

        # 涂白所有原文本行（原文区±1pt 全覆盖——即使该行没有对应译文行，
        # 避免中文译文比原文短时露出后半原文（日文残留））
        # 整页扫描底图（文字层可能是电子版/OCR，与底图存在偏移）时，逐行白块盖不严 →
        # 组内无照片时改用"组矩形大块涂白"（如静電群馬"发生情况"大段文字叠加）
        _page_area = page.rect.width * page.rect.height
        _gr = group["rect"]
        _gr_on_img = False
        _gr_img_area = 0.0
        for img in page_images.get(pg, []):
            if _page_area > 0 and (img.width * img.height) > _page_area * 0.6:
                continue  # 整页扫描底图不算"照片"（其文字需要被涂白）
            ix0 = max(_gr.x0, img.x0)
            iy0 = max(_gr.y0, img.y0)
            ix1 = min(_gr.x1, img.x1)
            iy1 = min(_gr.y1, img.y1)
            if ix1 > ix0 and iy1 > iy0:
                _gr_on_img = True
                _gr_img_area += (ix1 - ix0) * (iy1 - iy0)
        _gr_area = max(_gr.width * _gr.height, 1)
        # 与照片重叠 <10% 时仍用组块涂白（大段文字逐行白块盖不严扫描底偏移）
        _block_paint = bool(page_fullimage.get(pg)) and (
            not _gr_on_img or (_gr_img_area / _gr_area) < 0.1)

        if _block_paint:
            _bg = (1, 1, 1)
            if pm is not None:
                _bg = sample_bg_color(pm, _gr)
            _sh = page.new_shape()
            _sh.draw_rect(_vis_rect(page, fitz.Rect(_gr.x0 - 0.5, _gr.y0 - 0.5,
                                                    _gr.x1 + 0.5, _gr.y1 + 0.5)))
            _sh.finish(color=_bg, fill=_bg, width=0.5)
            _sh.commit(overlay=True)
        else:
            for row in rows:
                r = row["rect"]
                on_image = False
                for img in page_images.get(pg, []):
                    if (r.x0 < img.x1 and r.x1 > img.x0 and
                            r.y0 < img.y1 and r.y1 > img.y0):
                        on_image = True
                        break
                if _is_scanned_page(pg) and page_fullimage.get(pg):
                    on_image = False  # 整页图为扫描底（非照片），允许涂白
                bg = (1, 1, 1)
                if not on_image and pm is not None:
                    bg = sample_bg_color(pm, r)
                cx0, cy0, cx1, cy1 = _cover_rect_pad(r)
                # 用 Shape.commit(overlay=True) 而非 page.draw_rect：后者在本 PyMuPDF 版本
                # 对"扫描底图+OCR 文字层"的 PDF 实际落在背景层，盖不住图片上的原文（261009 案例）
                _sh = page.new_shape()
                _sh.draw_rect(_vis_rect(page, fitz.Rect(cx0, cy0, cx1, cy1)))
                _sh.finish(color=bg, fill=bg, width=0.5)
                _sh.commit(overlay=True)

        # 再涂白每条译文行实际矩形（尺寸由译文文本决定，确保译文底色与其区域一致）
        for i, line in enumerate(lines):
            row_ref = rows[min(i, len(rows) - 1)]
            r = row_ref["rect"]
            on_image = False
            for img in page_images.get(pg, []):
                if (r.x0 < img.x1 and r.x1 > img.x0 and
                        r.y0 < img.y1 and r.y1 > img.y0):
                    on_image = True
                    break
            if _is_scanned_page(pg) and page_fullimage.get(pg):
                on_image = False  # 扫描底整页图，译文带可涂白
            bg = (1, 1, 1)
            if not on_image and pm is not None:
                bg = sample_bg_color(pm, r)
            x, y = plan["line_xy"][i]
            wid = plan["line_w"][i]
            # 译文区竖直带与原文区统一（横扩按译文宽度）；基线在带内，
            # 避免译文区向下越入表格线
            cx0, cy0, cx1, cy1 = _cover_rect_pad(r)
            _sh = page.new_shape()
            _sh.draw_rect(_vis_rect(page, fitz.Rect(x - 1.2, cy0, x + wid + 1.2, cy1)))
            _sh.finish(color=bg, fill=bg, width=0.5)
            _sh.commit(overlay=True)

    # ========== 阶段2：按组写翻译文本（用阶段1的计划，坐标预计算好了） ==========
    small_count = 0          # 译文被缩到 7pt 以下的组数（结束时汇总提醒）
    min_small_fs = 99.0
    _font_pages = set()
    _fb_font_pages = set()
    _wrote_any = False
    for gi, group in enumerate(groups):
        translated = translation_map.get(group["text"], group["text"])
        if translated == group["text"]:
            continue

        page = pdf[group["page"]]
        if fontfile and page.number not in _font_pages:
            page.insert_font(fontname=fontname, fontfile=fontfile)
            _font_pages.add(page.number)
        plan = plans[gi]
        fontsize = plan["fontsize"]
        lines = plan["lines"]
        if fontsize < 7:
            small_count += 1
            min_small_fs = min(min_small_fs, fontsize)

        for i, line in enumerate(lines):
            # 逐行样式继承：颜色/粗体取该行 span（无则组级）
            c = plan["line_colors"][i]
            if c is not None:
                text_color = ((c >> 16) & 0xFF) / 255.0, ((c >> 8) & 0xFF) / 255.0, (c & 0xFF) / 255.0
            else:
                text_color = (0, 0, 0)
            is_bold = plan["line_bold"][i]

            line_font = fontname
            if fb_fontfile and font_obj is not None and any(not font_obj.has_glyph(ord(ch)) for ch in line):
                if page.number not in _fb_font_pages:
                    page.insert_font(fontname=fb_fontname, fontfile=fb_fontfile)
                    _fb_font_pages.add(page.number)
                line_font = fb_fontname

            x, y = plan["line_xy"][i]
            page.insert_text(
                _vis_pt(page, x, y), line,
                fontsize=fontsize,
                fontname=line_font,
                color=text_color,
                overlay=True,
                rotate=page.rotation,
            )
            _wrote_any = True
            if is_bold:
                page.insert_text(
                    _vis_pt(page, x + 0.4, y), line,
                    fontsize=fontsize,
                    fontname=line_font,
                    color=text_color,
                    overlay=True,
                    rotate=page.rotation,
                )

    if small_count:
        log(f"  ⚠️ {small_count} 处译文因空间不足缩小到 7pt 以下（最小 {min_small_fs:.1f}pt），"
            f"建议人工检查显示效果（可加大容器或精简译文改善）")

    if fontfile and _wrote_any:
        try:
            pdf.subset_fonts()
        except Exception as _sub_err:
            log(f"  [字体子集化跳过] {_sub_err}")

def is_text_pdf(pdf):
    total_text = 0
    for page in pdf:
        text = page.get_text().strip()
        total_text += len(text)
    return total_text > 20


def _has_unreliable_ocr_layer(page, img_area, page_area):
    """检测扫描件自带的隐藏OCR文字层（如扫描仪/一体机生成的 Tr=3 不可见文本层）：
    特征：整页大图覆盖（>50%页面积）、几乎无矢量绘图（<5）、且 texttrace 中 >=80% 为 type==3。"""
    if page_area <= 0 or img_area <= page_area * 0.5:
        return False
    try:
        if len(page.get_drawings()) >= 5:
            return False
        traces = page.get_texttrace()
        if not traces:
            return False
        inv = sum(1 for t in traces if t.get("type") == 3)
        return (inv / len(traces)) >= 0.8
    except Exception:
        return False


def _detect_raster_cells(arr, scale):
    """用 OpenCV 形态学检测扫描页图像中的闭合栅格表格单元格（视觉 pt 坐标）。
    仅保留轮廓树奇数深度内孔（闭合白格，天然支持大格内嵌说明框），按面积升序排列。"""
    try:
        import cv2
        import numpy as np
    except Exception:
        return []
    try:
        gray = cv2.cvtColor(arr, cv2.COLOR_RGB2GRAY)
        bw = cv2.adaptiveThreshold(
            ~gray, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY, 15, -2)
        hk = max(int(25 * scale), 30)
        vk = max(int(12 * scale), 20)
        h_mask = cv2.morphologyEx(
            bw, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (hk, 1)))
        v_mask = cv2.morphologyEx(
            bw, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (1, vk)))
        grid = cv2.dilate(
            cv2.bitwise_or(h_mask, v_mask), np.ones((3, 3), np.uint8), iterations=1)
        cnts, hier = cv2.findContours(grid, cv2.RETR_TREE, cv2.CHAIN_APPROX_SIMPLE)
        if hier is None:
            return []
        h_arr = hier[0]
        page_area = arr.shape[0] * arr.shape[1]
        cells = []
        for i, c in enumerate(cnts):
            depth = 0
            cur = h_arr[i][3]
            while cur != -1:
                depth += 1
                cur = h_arr[cur][3]
            if depth % 2 == 0:
                continue  # 偶数为线条外轮廓或表格内嵌线条，奇数为闭合空白单元格内孔
            x, y, w, h = cv2.boundingRect(c)
            area = w * h
            if w > 14 * scale and h > 9 * scale and area < page_area * 0.48:
                cells.append(fitz.Rect(x / scale, y / scale, (x + w) / scale, (y + h) / scale))
        cells.sort(key=lambda r: r.width * r.height)
        return cells
    except Exception:
        return []


_SCAN_NEW_PARA_RE = re.compile(
    r'^\s*(?:第[一二三四五六七八九十百零\d]+[条章款节项]'
    r'|[（(]第?\s*[\d一二三四五六七八九十]+\s*[阶段条章节项)）]'
    r'|\d+\s*[、.．)）]|[①-⑳・•※【])'
)


# ---------- 扫描版 PDF：OCR 提取 ----------
_OCR_ENGINE = None


def _get_ocr_engine():
    """懒加载 RapidOCR（日文模型，modelscope 源，已缓存到 .venv 包内）"""
    global _OCR_ENGINE
    if _OCR_ENGINE is None:
        from rapidocr import RapidOCR, LangRec
        log("  [OCR] 加载 RapidOCR 引擎（首次加载稍慢）...")
        _OCR_ENGINE = RapidOCR(params={
            "Det.lang_type": LangRec.JAPAN,
            "Rec.lang_type": LangRec.JAPAN,
        })
    return _OCR_ENGINE


def _estimate_ocr_fontsize(rect, text, cell_rect=None):
    """估算 OCR 文本框字号：
    - 竖排框（高>宽×1.5）按字宽/每字高估算（兼容 261009 竖排标题修复）
    - 横排框受字符有效 em 宽上限与单行表格格高上限双重约束（避免手写草书撑成巨字）"""
    if rect.height > rect.width * 1.5:
        _n = max(len(text.strip()), 1)
        return max(min(rect.width * 0.9, rect.height / _n * 0.9), 6)
    fs = max(rect.height * 0.78, 6)
    _txt_s = text.strip()
    _em_n = sum(1.0 if ord(ch) > 127 else 0.55 for ch in _txt_s)
    if _em_n >= 2.2:
        fs = min(fs, max((rect.width / _em_n) * 1.15, 7.0))
    if cell_rect is not None and cell_rect.height < 32:
        fs = min(fs, max(cell_rect.height * 0.65, 7.5))
    return fs


def _is_red_stamp_box(arr, rect, scale):
    """检测扫描页上的红色公章/受控章文本框：红墨像素占非白笔画比例 >=50% 时跳过不抹白不翻译"""
    if rect.width > 95 or rect.height > 95:
        return False
    try:
        x0 = max(int(rect.x0 * scale), 0)
        y0 = max(int(rect.y0 * scale), 0)
        x1 = min(int(rect.x1 * scale), arr.shape[1])
        y1 = min(int(rect.y1 * scale), arr.shape[0])
        if x1 <= x0 or y1 <= y0:
            return False
        crop = arr[y0:y1, x0:x1].astype("int16")
        ink = crop.min(axis=2) < 215
        n_ink = int(ink.sum())
        if n_ink < 12:
            return False
        red_ink = ink & ((crop[:, :, 0] - crop[:, :, 1]) > 28) & ((crop[:, :, 0] - crop[:, :, 2]) > 22)
        return (float(red_ink.sum()) / n_ink) >= 0.50
    except Exception:
        return False


def extract_texts_from_scanned_pdf(pdf, dpi=250, pages=None):
    """扫描版 PDF 提取：每页渲染图像 → OpenCV 检测闭合栅格单元格 → RapidOCR →
    跳过红色公章 → 跨格手写框按格切分重识别（低置信度自动走多模态 VLM 复核）→
    仅在同单元格内合并行与段落。
    pages：只处理指定页号集合（None=全部页；供混合 PDF 逐页分流用）。
    返回 (groups, unique_texts, text_to_id)，结构与 extract_texts_from_pdf 一致，
    写回/翻译流程可直接复用。"""
    from PIL import Image
    import numpy as np
    try:
        import cv2 as _cv2
    except Exception:
        _cv2 = None

    groups = []
    unique_texts = []
    text_to_id = {}
    scale = dpi / 72.0
    engine = _get_ocr_engine()
    vlm_ok = _can_reach_api_fast(API_URL)

    for pi, page in enumerate(pdf):
        if pages is not None and pi not in pages:
            continue
        pm = page.get_pixmap(dpi=dpi, colorspace=fitz.csRGB)
        img = Image.frombytes("RGB", (pm.width, pm.height), pm.samples)
        arr = np.asarray(img)
        raster_cells = _detect_raster_cells(arr, scale)

        def _find_cell(pt_x, pt_y):
            """返回包含 (pt_x, pt_y) 的最小面积栅格单元格索引（无则 None）"""
            for ci, cr in enumerate(raster_cells):
                if cr.x0 <= pt_x <= cr.x1 and cr.y0 <= pt_y <= cr.y1:
                    return ci
            return None

        out = engine(arr)
        rows = []
        raw_items = zip(out.boxes, out.txts, out.scores) if (out and out.boxes is not None) else []
        for bx, txt, sc in raw_items:
            try:
                sc_f = float(sc)
                if not txt or sc_f < 0.30:
                    continue
                x0 = min(p[0] for p in bx)
                y0 = min(p[1] for p in bx)
                x1 = max(p[0] for p in bx)
                y1 = max(p[1] for p in bx)
            except Exception:
                continue
            r = fitz.Rect(x0 / scale, y0 / scale, x1 / scale, y1 / scale)
            txt_clean = txt.strip()
            if not txt_clean:
                continue
            # 跳过红色印章/受控章（保留原件红章不涂白不翻译）
            if _is_red_stamp_box(arr, r, scale):
                continue

            # 跨同排多格的 OCR 框（常见于手写签名触碰竖线导致连框）→ 按单元格横界切片重跑单格 OCR
            split_done = False
            if _cv2 is not None and raster_cells and r.width > r.height * 1.3:
                hit_cells = []
                for ci, cr in enumerate(raster_cells):
                    ov_y = min(r.y1, cr.y1) - max(r.y0, cr.y0)
                    ov_x = min(r.x1, cr.x1) - max(r.x0, cr.x0)
                    if ov_y > min(r.height, cr.height) * 0.4 and ov_x > min(cr.width * 0.25, 8.0):
                        hit_cells.append((ci, cr))
                # 排除包含其它命中格的父大格，仅保留最内层同排相邻格
                leaf_hits = []
                for ci, cr in hit_cells:
                    is_parent = any(
                        cj != ci and cr.x0 <= c2.x0 + 1 and cr.y0 <= c2.y0 + 1
                        and cr.x1 >= c2.x1 - 1 and cr.y1 >= c2.y1 - 1
                        for cj, c2 in hit_cells
                    )
                    if not is_parent:
                        leaf_hits.append((ci, cr))
                leaf_hits.sort(key=lambda it: it[1].x0)
                if len(leaf_hits) >= 2:
                    sub_rows = []
                    pad = 16
                    for ci, cr in leaf_hits:
                        cx0_pt = max(cr.x0 + 1.0, 0.0)
                        cx1_pt = min(cr.x1 - 1.0, arr.shape[1] / scale)
                        cy0_pt = max(cr.y0 - 3.0, min(r.y0, cr.y0) - 1.0, 0.0)
                        cy1_pt = min(cr.y1 + 2.0, max(r.y1, cr.y1) + 1.0, arr.shape[0] / scale)
                        px0, py0 = int(cx0_pt * scale), int(cy0_pt * scale)
                        px1, py1 = int(cx1_pt * scale), int(cy1_pt * scale)
                        if px1 - px0 < 8 or py1 - py0 < 8:
                            continue
                        raw_slice = arr[py0:py1, px0:px1]
                        crop = _cv2.copyMakeBorder(
                            raw_slice, pad, pad, pad, pad,
                            _cv2.BORDER_CONSTANT, value=(255, 255, 255))
                        sub_out = engine(crop)
                        cell_sub = []
                        best_sc = 0.0
                        if sub_out and getattr(sub_out, "boxes", None) is not None:
                            for sbx, stxt, ssc in zip(sub_out.boxes, sub_out.txts, sub_out.scores):
                                try:
                                    ssc_f = float(ssc)
                                    if not stxt or not stxt.strip() or ssc_f < 0.45:
                                        continue
                                    sx0 = min(p[0] for p in sbx)
                                    sy0 = min(p[1] for p in sbx)
                                    sx1 = max(p[0] for p in sbx)
                                    sy1 = max(p[1] for p in sbx)
                                except Exception:
                                    continue
                                sr = fitz.Rect(
                                    max(cx0_pt, cx0_pt + (sx0 - pad) / scale),
                                    max(cy0_pt, cy0_pt + (sy0 - pad) / scale),
                                    min(cx1_pt, cx0_pt + (sx1 - pad) / scale),
                                    min(cy1_pt, cy0_pt + (sy1 - pad) / scale),
                                )
                                if sr.width <= 1 or sr.height <= 1 or _is_red_stamp_box(arr, sr, scale):
                                    continue
                                s_clean = stxt.strip()
                                best_sc = max(best_sc, ssc_f)
                                cell_sub.append({
                                    "text": s_clean, "rect": sr,
                                    "fontsize": _estimate_ocr_fontsize(sr, s_clean, cr),
                                    "color": 0, "flags": 0, "cell_id": ci, "raw_sc": ssc_f,
                                })
                        # 跨格切分格漏检或置信度偏低（手写签名/日期）→ 尝试多模态大模型小图复核
                        if vlm_ok and _VLM_SUPPORT_CACHE.get(API_URL) is not False and (not cell_sub or best_sc < 0.86):
                            sr_chk = fitz.Rect(cr.x0 + 1.5, cr.y0 + 1.5, cr.x1 - 1.5, cr.y1 - 1.5)
                            if not _is_red_stamp_box(arr, sr_chk, scale):
                                vlm_txt = _vlm_ocr_crop(raw_slice)
                                if vlm_txt:
                                    if cell_sub:
                                        uni = fitz.Rect(
                                            min(x["rect"].x0 for x in cell_sub),
                                            min(x["rect"].y0 for x in cell_sub),
                                            max(x["rect"].x1 for x in cell_sub),
                                            max(x["rect"].y1 for x in cell_sub),
                                        )
                                        cell_sub = [{
                                            "text": vlm_txt, "rect": uni,
                                            "fontsize": _estimate_ocr_fontsize(uni, vlm_txt, cr),
                                            "color": 0, "flags": 0, "cell_id": ci, "raw_sc": 0.99,
                                        }]
                                    else:
                                        cell_sub = [{
                                            "text": vlm_txt, "rect": sr_chk,
                                            "fontsize": _estimate_ocr_fontsize(sr_chk, vlm_txt, cr),
                                            "color": 0, "flags": 0, "cell_id": ci, "raw_sc": 0.99,
                                        }]
                        if cell_sub:
                            sub_rows.extend(cell_sub)
                    if sub_rows:
                        rows.extend(sub_rows)
                        split_done = True

            if not split_done:
                if sc_f < 0.45:
                    continue
                cid = _find_cell((r.x0 + r.x1) / 2, (r.y0 + r.y1) / 2)
                c_rect = raster_cells[cid] if cid is not None else None
                rows.append({
                    "text": txt_clean, "rect": r,
                    "fontsize": _estimate_ocr_fontsize(r, txt_clean, c_rect),
                    "color": 0, "flags": 0, "cell_id": cid, "raw_sc": sc_f,
                })

        # 普通低置信度框（<0.82，每页最多取最低 10 个）并发调用多模态复核
        low_conf = [rw for rw in rows if rw.get("raw_sc", 1.0) < 0.82]
        if low_conf and vlm_ok and _VLM_SUPPORT_CACHE.get(API_URL) is not False:
            low_conf.sort(key=lambda rw: rw.get("raw_sc", 1.0))
            low_conf = low_conf[:10]
            from concurrent.futures import ThreadPoolExecutor

            def _recheck_one(rw):
                rr = rw["rect"]
                px0 = max(int((rr.x0 - 2.0) * scale), 0)
                py0 = max(int((rr.y0 - 2.0) * scale), 0)
                px1 = min(int((rr.x1 + 2.0) * scale), arr.shape[1])
                py1 = min(int((rr.y1 + 2.0) * scale), arr.shape[0])
                if px1 - px0 < 8 or py1 - py0 < 8:
                    return None
                return rw, _vlm_ocr_crop(arr[py0:py1, px0:px1])

            try:
                with ThreadPoolExecutor(max_workers=BATCH_CONCURRENCY) as ex:
                    for res in ex.map(_recheck_one, low_conf):
                        if not res:
                            continue
                        rw, vt = res
                        if vt:
                            rw["text"] = vt
                            c_rect = raster_cells[rw["cell_id"]] if rw.get("cell_id") is not None else None
                            rw["fontsize"] = _estimate_ocr_fontsize(rw["rect"], vt, c_rect)
                            rw["raw_sc"] = 0.99
            except Exception:
                pass

        # 按单元格分桶处理（同格内才允许横/纵向合并，杜绝跨格串字及多列交替打断段落）
        buckets = {}
        for row in rows:
            buckets.setdefault(row.get("cell_id"), []).append(row)

        free_rows = buckets.get(None, [])
        # 用宽行 85% 分位数估正文右界，避免角落孤立印章/页眉撑大右界导致满行被误切为短行
        wide_x1 = sorted(r["rect"].x1 for r in free_rows if r["rect"].width > page.rect.width * 0.35)
        if wide_x1:
            body_right = wide_x1[min(int(len(wide_x1) * 0.85), len(wide_x1) - 1)]
        else:
            body_right = max((r["rect"].x1 for r in free_rows), default=page.rect.width * 0.85)

        for cid, brows in buckets.items():
            # 1) 同一 y 带内、x 紧邻且同 cell_id 的框合并为一行
            brows.sort(key=lambda r: (round(r["rect"].y1, 1), r["rect"].x0))
            merged = []
            for row in brows:
                if merged:
                    last = merged[-1]
                    dy = abs((row["rect"].y0 + row["rect"].y1) / 2 - (last["rect"].y0 + last["rect"].y1) / 2)
                    gap = row["rect"].x0 - last["rect"].x1
                    # 仅"都是横排形"的框才按同一行合并——否则竖排列框（高>>宽）会被
                    # 旁边紧贴的横排块（如"重大災害対策会議"与右侧"PAC製：…"）并入同组
                    _both_wide_form = (row["rect"].height <= row["rect"].width * 1.2
                                       and last["rect"].height <= last["rect"].width * 1.2)
                    if (_both_wide_form and row.get("cell_id") == last.get("cell_id")
                            and dy < max(row["rect"].height, last["rect"].height) * 0.6
                            and -4 < gap < last["fontsize"] * 2.2):
                        nb = fitz.Rect(min(last["rect"].x0, row["rect"].x0),
                                       min(last["rect"].y0, row["rect"].y0),
                                       max(last["rect"].x1, row["rect"].x1),
                                       max(last["rect"].y1, row["rect"].y1))
                        last["text"] = last["text"] + row["text"]
                        last["rect"] = nb
                        last["fontsize"] = max(last["fontsize"], row["fontsize"])
                        continue
                merged.append(dict(row))

            # 2) 垂直合并成"段落组"
            merged.sort(key=lambda r: (round(r["rect"].y0, 1), r["rect"].x0))
            paragraphs = []
            cur = []
            for row in merged:
                if cur:
                    last = cur[-1]
                    dy = row["rect"].y0 - last["rect"].y1
                    fs_ref = max(last["fontsize"], row["fontsize"])
                    y_ok = -2.5 < dy < fs_ref * 1.15
                    prev_end = last["text"].rstrip()
                    cont = not prev_end.endswith(("。", "．", ".", "！", "？", "!", "?"))
                    # 条款/序号/项目符号开头必起新段
                    new_para_head = bool(_SCAN_NEW_PARA_RE.match(row["text"]))
                    # 自由正文上一行未到右边界，或宽表格格内上一行明显是短小标题（如"対策"/"出席者"），必起新段
                    if cid is None:
                        prev_short = last["rect"].x1 < body_right - fs_ref * 3.8
                    else:
                        _cw = raster_cells[cid].width
                        prev_short = (_cw > 120) and (last["rect"].x1 < raster_cells[cid].x0 + _cw * 0.55)
                    # 首行缩进/悬挂缩进容差：首两行间放宽到 3.6*fs，后续行收敛到 1.6*fs
                    x_tol = fs_ref * 3.6 if len(cur) == 1 else fs_ref * 1.6
                    x_ok = abs(row["rect"].x0 - last["rect"].x0) < x_tol
                    if y_ok and cont and not new_para_head and not prev_short and x_ok:
                        cur.append(row)
                        continue
                if cur:
                    paragraphs.append(cur)
                cur = [row]
            if cur:
                paragraphs.append(cur)

            container = raster_cells[cid] if cid is not None else None
            for para in paragraphs:
                para_text = "".join(r["text"] for r in para).strip()
                if not para_text:
                    continue
                p_rect = fitz.Rect(
                    min(r["rect"].x0 for r in para),
                    min(r["rect"].y0 for r in para),
                    max(r["rect"].x1 for r in para),
                    max(r["rect"].y1 for r in para),
                )
                if para_text in text_to_id:
                    idx = text_to_id[para_text]
                else:
                    idx = len(unique_texts)
                    text_to_id[para_text] = idx
                    unique_texts.append(para_text)
                groups.append({
                    "id": idx, "text": para_text, "rect": p_rect,
                    "page": pi, "cell": cid, "container": container, "rows": para,
                    "fontsize": max(r["fontsize"] for r in para), "origin": None,
                    "color": 0, "flags": 0,
                })
    return groups, unique_texts, text_to_id


def _cluster_values(values, tolerance):
    """将数值聚类，返回每个值的簇ID"""
    sorted_vals = sorted(set(values))
    clusters = {}
    cluster_id = 0
    last_val = None
    for v in sorted_vals:
        if last_val is None or v - last_val > tolerance:
            cluster_id += 1
        clusters[v] = cluster_id
        last_val = v
    return clusters


def _detect_column_boundaries(x0_list, gap_threshold=25):
    """按列间隙检测列边界：x0值的大跳跃（>gap_threshold）视为列分界。
    返回 [(col_min, col_max), ...] 每列的x范围。"""
    sorted_x0 = sorted(set(x0_list))
    columns = []
    col_start = sorted_x0[0]
    col_end = sorted_x0[0]

    for x0 in sorted_x0[1:]:
        if x0 - col_end > gap_threshold:
            columns.append((col_start, col_end))
            col_start = x0
        col_end = x0
    columns.append((col_start, col_end))
    return columns


def _assign_to_column(x0, columns):
    """将x0分配到最近的列"""
    for ci, (col_min, col_max) in enumerate(columns):
        if x0 >= col_min - 5 and x0 <= col_max + 5:
            return ci
    # 找最近的列
    best_ci = 0
    best_dist = float("inf")
    for ci, (col_min, col_max) in enumerate(columns):
        mid = (col_min + col_max) / 2
        dist = abs(x0 - mid)
        if dist < best_dist:
            best_dist = dist
            best_ci = ci
    return best_ci


def _collect_pdf_lines(pdf_path):
    """收集原 PDF 的"深色竖线/细矩形边"：返回 [(x, y0, y1)]（表格竖线真值）。
    仅取深色（黑）线条，排除浅色色块/涂白矩形的边缘。"""
    lines = []
    try:
        doc = fitz.open(pdf_path)
        for page in doc:
            for d in page.get_drawings():
                f = d.get('fill')
                c = d.get('color')
                dark = False
                for col in (f, c):
                    if col and (col[0] + col[1] + col[2]) < 1.5:
                        dark = True
                if not dark:
                    continue
                for item in d.get('items', []):
                    t = item[0]
                    if t == 'l':
                        p1, p2 = item[1], item[2]
                        if abs(p1.x - p2.x) < 1.2 and abs(p1.y - p2.y) > 4:
                            lines.append((p1.x, min(p1.y, p2.y), max(p1.y, p2.y)))
                    elif t == 're':
                        r = item[1]
                        if r.height > 4:
                            lines.append((r.x0, r.y0, r.y1))
                            lines.append((r.x1, r.y0, r.y1))
        doc.close()
    except Exception:
        pass
    return lines


def _split_tab_cells(doc, pdf_path):
    """pdf2docx 会把原 PDF 中"无分界线的相邻几格"误合并为一个跨列格
    （文本用 <w:tab/> 连接，如 '場所名\t静電'、'08月29日(土)\t15:45 頃'）。
    按 tab 拆回多个 gs=1 的格（还原列结构），并从原 PDF 采样每格底色回填
    （如"静電"格的粉底 #ffccff）；拆缝边框以原 PDF 线条为真值（无线→nil）。
    必须在提取 positions 之前调用（会改变表格结构）。"""
    import os as _os
    import copy as _copy
    from collections import Counter
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    if not pdf_path or not _os.path.exists(pdf_path):
        return
    try:
        pdf_doc = fitz.open(pdf_path)
    except Exception:
        return
    try:
        lines = _collect_pdf_lines(pdf_path)
    except Exception:
        lines = []
    _cache = {}

    def _find(text):
        """文本在 PDF 中的位置：[(page_idx, rect)]；多长度前缀回退。
        允许 2 字（如"静電"）：调用方用 y 带筛选排除正文里的同词误配。"""
        full = (text or '').strip()
        if not full:
            return []
        for L in (10, 8, 5, 3, 2):
            k = full[:L]
            if len(k) < 2:
                break
            if k not in _cache:
                out = []
                for pi, page in enumerate(pdf_doc):
                    try:
                        out.extend((pi, r) for r in page.search_for(k))
                    except Exception:
                        pass
                _cache[k] = out
            if _cache[k]:
                return _cache[k]
        return []

    def _sample_fill(page_idx, rect):
        """按文本 bbox 外扩 2pt 采样主色：近白返回 None，否则 6 位 hex"""
        try:
            page = pdf_doc[page_idx]
            clip = fitz.Rect(rect.x0 - 2, rect.y0 - 2, rect.x1 + 2, rect.y1 + 2) & page.rect
            if clip.is_empty or clip.width < 1 or clip.height < 1:
                return None
            pix = page.get_pixmap(clip=clip, matrix=fitz.Matrix(2, 2), alpha=False)
            cnt = Counter()
            s = pix.samples
            n = pix.n
            total = pix.width * pix.height
            for i in range(0, total, 3):
                o = i * n
                cnt[(s[o], s[o + 1], s[o + 2])] += 1
            if not cnt:
                return None
            color, _c = cnt.most_common(1)[0]
            if color[0] > 235 and color[1] > 235 and color[2] > 235:
                return None
            return '%02X%02X%02X' % color
        except Exception:
            return None

    def _split_runs_by_tab(p):
        """把段落的 run 序列按 <w:tab/> 分隔成多段；返回 [(runs, text), ...] 或 None"""
        parts = []
        cur_runs, cur_text = [], []
        for child in p:
            if child.tag != qn('w:r'):
                continue
            has_tab = child.find(qn('w:tab')) is not None
            t = ''.join(x.text or '' for x in child.iter(qn('w:t')))
            if has_tab:
                if t:
                    return None
                parts.append((cur_runs, ''.join(cur_text)))
                cur_runs, cur_text = [], []
            else:
                cur_runs.append(child)
                cur_text.append(t)
        parts.append((cur_runs, ''.join(cur_text)))
        return parts

    _AFTER = ('w:shd', 'w:noWrap', 'w:tcMar', 'w:textDirection', 'w:tcFitText', 'w:vAlign', 'w:hideMark')

    def _insert_ordered(tcPr, el):
        ref = None
        for tag in _AFTER:
            e = tcPr.find(qn(tag))
            if e is not None:
                ref = e
                break
        if ref is not None:
            ref.addprevious(el)
        else:
            tcPr.append(el)

    def _set_shd(tcPr, fill_hex):
        old = tcPr.find(qn('w:shd'))
        if old is not None:
            tcPr.remove(old)
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), 'clear')
        shd.set(qn('w:color'), 'auto')
        shd.set(qn('w:fill'), fill_hex)
        _insert_ordered(tcPr, shd)

    def _set_border(tcPr, tag, val):
        tcb = tcPr.find(qn('w:tcBorders'))
        if tcb is None:
            tcb = OxmlElement('w:tcBorders')
            _insert_ordered(tcPr, tcb)
        b = tcb.find(qn(tag))
        if b is None:
            b = OxmlElement(tag)
            tcb.append(b)
        b.set(qn('w:val'), val)
        if val == 'nil':
            for a in ('w:sz', 'w:color'):
                if b.get(qn(a)) is not None:
                    del b.attrib[qn(a)]

    for tbl in doc.tables:
        grid_w = []
        grid_el = tbl._tbl.find(qn('w:tblGrid'))
        if grid_el is not None:
            for gc in grid_el.findall(qn('w:gridCol')):
                try:
                    grid_w.append(int(gc.get(qn('w:w')) or 0))
                except Exception:
                    grid_w.append(0)

        for tr in list(tbl._tbl.iter(qn('w:tr'))):
            col = 0
            for tc in list(tr.findall(qn('w:tc'))):
                tcPr = tc.find(qn('w:tcPr'))
                gs = 1
                if tcPr is not None:
                    g = tcPr.find(qn('w:gridSpan'))
                    if g is not None:
                        try:
                            gs = int(g.get(qn('w:val')) or 1)
                        except Exception:
                            gs = 1
                if gs < 2:
                    col += gs
                    continue
                ps = tc.findall(qn('w:p'))
                if len(ps) != 1 or ps[0].find('.//' + qn('w:tab')) is None:
                    col += gs
                    continue
                parts = _split_runs_by_tab(ps[0])
                if not parts or len(parts) != gs or any(not t.strip() for _r, t in parts):
                    col += gs
                    continue
                found = [(_find(t) or []) for _r, t in parts]
                if any(not f for f in found):
                    col += gs
                    continue
                r0 = found[0][0]
                band = (r0[1].y0 - 24, r0[1].y1 + 24)
                chosen = [r0]
                for f in found[1:]:
                    pick = None
                    for pc in f:
                        if pc[1].y0 <= band[1] and pc[1].y1 >= band[0]:
                            pick = pc
                            break
                    if pick is None:
                        pick = f[0]
                    chosen.append(pick)
                fills = [_sample_fill(pi_, r_) for pi_, r_ in chosen]
                keep = []
                for i in range(len(chosen) - 1):
                    a = chosen[i][1]
                    b = chosen[i + 1][1]
                    xa, xb = a.x1, b.x0
                    hit = False
                    for lx, ly0, ly1 in lines:
                        if xa - 3 <= lx <= xb + 3 and ly0 <= max(a.y1, b.y1) + 1 and ly1 >= min(a.y0, b.y0) - 1:
                            hit = True
                            break
                    keep.append(hit)

                # ---- 执行拆分 ----
                def _split_tc_pr(ntc, gi):
                    """改一格拆分后的 tcPr：gridSpan=1、列宽取 grid、拆缝无线则 nil"""
                    ntcPr = ntc.find(qn('w:tcPr'))
                    if ntcPr is None:
                        return
                    g = ntcPr.find(qn('w:gridSpan'))
                    if g is not None:
                        ntcPr.remove(g)
                    if col + gi < len(grid_w) and grid_w[col + gi] > 0:
                        tw = ntcPr.find(qn('w:tcW'))
                        if tw is None:
                            tw = OxmlElement('w:tcW')
                            ntcPr.insert(0, tw)
                        tw.set(qn('w:type'), 'dxa')
                        tw.set(qn('w:w'), str(grid_w[col + gi]))
                    if gi > 0 and not keep[gi - 1]:
                        _set_border(ntcPr, 'w:start', 'nil')
                    if gi < gs - 1 and not keep[gi]:
                        _set_border(ntcPr, 'w:end', 'nil')

                extras = [_copy.deepcopy(tc) for _ in range(gs - 1)]
                for gi, ntc in enumerate([tc] + extras):
                    _split_tc_pr(ntc, gi)
                    np_ = ntc.find(qn('w:p'))
                    for r in list(np_.findall(qn('w:r'))):
                        np_.remove(r)
                    for r_el in parts[gi][0]:
                        np_.append(_copy.deepcopy(r_el))
                    ntcPr = ntc.find(qn('w:tcPr'))
                    if ntcPr is not None and fills[gi]:
                        _set_shd(ntcPr, fills[gi])
                prev = tc
                for ntc in extras:
                    prev.addnext(ntc)
                    prev = ntc
                # 同步拆后续行同列的 vMerge 延续格（空结构格；否则合并格数不齐）
                nxt = tr.getnext()
                while nxt is not None:
                    if nxt.tag != qn('w:tr'):
                        nxt = nxt.getnext()
                        continue
                    c2 = 0
                    hit2 = None
                    for tc2 in nxt.findall(qn('w:tc')):
                        tcPr2 = tc2.find(qn('w:tcPr'))
                        gs2 = 1
                        if tcPr2 is not None:
                            g2 = tcPr2.find(qn('w:gridSpan'))
                            if g2 is not None:
                                try:
                                    gs2 = int(g2.get(qn('w:val')) or 1)
                                except Exception:
                                    gs2 = 1
                        if c2 <= col < c2 + gs2:
                            hit2 = (tc2, tcPr2, gs2)
                            break
                        c2 += gs2
                    if hit2 is None:
                        break
                    tc2, tcPr2, gs2 = hit2
                    v2 = tcPr2.find(qn('w:vMerge')) if tcPr2 is not None else None
                    if v2 is None or (v2.get(qn('w:val')) or 'continue') != 'continue' or gs2 != gs:
                        break
                    extras2 = [_copy.deepcopy(tc2) for _ in range(gs - 1)]
                    for gi, ntc in enumerate([tc2] + extras2):
                        _split_tc_pr(ntc, gi)
                    prev2 = tc2
                    for ntc in extras2:
                        prev2.addnext(ntc)
                        prev2 = ntc
                    nxt = nxt.getnext()
                col += gs
    pdf_doc.close()


def _clean_fake_borders(doc, pdf_path):
    """边框清洗（以原 PDF 线条为真值）：
    对 docx 表格的每个"相邻 cell 边界"：
      - 用 cell 文字在原 PDF 中的实际位置定位"边界区间 (A右缘, B左缘)"与"行 y 带"
      - 该区间内、行 y 带内若有原 PDF 深色竖线 → 真列线，保留
      - 无 → pdf2docx 按文字间隙误切的假缝，清掉 A.end / B.start 边框
      - 文本搜索失败的边界保守保留（宁多线不误删）
    必须在"译文替换前"调用（此时 docx 文字与原 PDF 一致）。
    """
    from docx.oxml.ns import qn
    try:
        lines = _collect_pdf_lines(pdf_path)
        pdf_doc = fitz.open(pdf_path)
    except Exception:
        return
    if not lines:
        pdf_doc.close()
        return

    _cache = {}

    def _matches(text):
        """多长度前缀回退搜索：长文本文本可能因多语言层/重复拼接导致整段搜索失败，
        依次尝试 10/8/5/3 字前缀，取第一个能搜到的。"""
        full = (text or '').strip()
        if not full:
            return []
        for L in (10, 8, 5, 3):
            k = full[:L]
            if len(k) < 3:
                break
            if k in _cache:
                if _cache[k]:
                    return _cache[k]
                continue
            out = []
            for page in pdf_doc:
                try:
                    out.extend(page.search_for(k))
                except Exception:
                    pass
            _cache[k] = out
            if out:
                return out
        return []

    def _nil_border(tc, tag):
        tcPr = tc.find(qn('w:tcPr'))
        borders = tcPr.find(qn('w:tcBorders')) if tcPr is not None else None
        if borders is None:
            return
        b = borders.find(qn(tag))
        if b is not None:
            b.set(qn('w:val'), 'nil')

    def _merge_cell_pair(tc_a, tc_b):
        """【当前未使用】把 tc_b 的内容并入 tc_a（pdf2docx 把原 PDF 同一格误拆成两个）。
        弃用原因：结构一变，替换循环的 (ri,ci) 旧索引就会写入合并格造成覆盖丢失；
        碎标题合并将来改用专门机制（行级文本合并翻译）。"""
        from lxml import etree as _et
        a_ps = list(tc_a.findall(qn('w:p')))
        b_ps = list(tc_b.findall(qn('w:p')))
        if a_ps and b_ps:
            last_a = a_ps[-1]
            first_b = b_ps[0]
            for child in list(first_b):
                if child.tag in (qn('w:r'), qn('w:hyperlink')):
                    last_a.append(child)
            del b_ps[0]
            for p in b_ps:
                tc_a.append(p)
        elif b_ps:
            for p in b_ps:
                tc_a.append(p)
        # 其余子元素（图片等）也移过去
        for child in list(tc_b):
            if child.tag == qn('w:tcPr'):
                continue
            if child.tag == qn('w:p'):
                continue
            tc_a.append(child)
        tcPr_a = tc_a.find(qn('w:tcPr'))
        tcPr_b = tc_b.find(qn('w:tcPr'))

        def _get(tcPr, tag, attr):
            if tcPr is None:
                return None
            el = tcPr.find(qn(tag))
            if el is None:
                return None
            try:
                return int(el.get(qn(attr)) or 0)
            except Exception:
                return None

        if tcPr_a is not None:
            sa = _get(tcPr_a, 'w:gridSpan', 'w:val') or 1
            sb = _get(tcPr_b, 'w:gridSpan', 'w:val') or 1
            if sa + sb > 1:
                gs = tcPr_a.find(qn('w:gridSpan'))
                if gs is None:
                    gs = _et.SubElement(tcPr_a, qn('w:gridSpan'))
                    tcW_el = tcPr_a.find(qn('w:tcW'))
                    if tcW_el is not None:
                        tcW_el.addnext(gs)
                gs.set(qn('w:val'), str(sa + sb))
            wa = _get(tcPr_a, 'w:tcW', 'w:w')
            wb = _get(tcPr_b, 'w:tcW', 'w:w')
            if wa is not None and wb is not None:
                tcW_el = tcPr_a.find(qn('w:tcW'))
                if tcW_el is not None:
                    tcW_el.set(qn('w:w'), str(wa + wb))
        tc_b.getparent().remove(tc_b)

    def _row_y_band(cell_texts):
        """行 y 带：行内所有 cell 的匹配 y0 聚类，取最大簇（容差 5pt）"""
        ys = []
        for t in cell_texts:
            for r in _matches(t):
                ys.append(r.y0)
        if not ys:
            return None
        ys.sort()
        best = cur = [ys[0]]
        for y in ys[1:]:
            if y - cur[-1] <= 5:
                cur.append(y)
            else:
                if len(cur) > len(best):
                    best = cur
                cur = [y]
        if len(cur) > len(best):
            best = cur
        return (best[0], best[-1], sum(best) / len(best))

    for tbl in doc.tables:
        try:
            for tr in tbl._tbl.iter(qn('w:tr')):
                tcs = tr.findall(qn('w:tc'))
                if len(tcs) < 2:
                    continue
                texts = [''.join(tc.itertext()).strip().replace('\n', '') for tc in tcs]
                band = _row_y_band([t for t in texts if t])
                if band is None:
                    continue
                y0, y1, ymid = band

                # 每个 cell 取"y 靠近行带"的最佳匹配
                rects = []
                for t in texts:
                    best = None
                    for r in _matches(t):
                        if y0 - 6 <= r.y0 <= y1 + 6:
                            if best is None or abs(r.y0 - ymid) < abs(best.y0 - ymid):
                                best = r
                    rects.append(best)

                # 相邻 cell 边界：区间 (A右缘, B左缘) 内、行带内有线→保留（真列线）；
                # 无线→pdf2docx 按文字间隙误加的假线 → 仅清除边框（不改格子结构：
                # 结构一变，替换循环的 (ri, ci) 旧索引就会写错格；碎标题合并留待后续专门机制）
                for i in range(len(tcs) - 1):
                    A, B = rects[i], rects[i + 1]
                    if A is None or B is None:
                        continue
                    xa, xb = A.x1, B.x0
                    if xb <= xa - 2:
                        continue
                    ry0, ry1 = min(A.y0, B.y0), max(A.y1, B.y1)
                    hit = False
                    for lx, ly0, ly1 in lines:
                        if xa - 1 <= lx <= xb + 1 and ly0 <= ry1 + 1 and ly1 >= ry0 - 1:
                            hit = True
                            break
                    if not hit:
                        _nil_border(tcs[i], 'w:end')
                        _nil_border(tcs[i + 1], 'w:start')
        except Exception:
            continue
    pdf_doc.close()


def create_docx_pdf2docx(pdf_path, output):
    """
    Word翻译版（pdf2docx方案）：保留可编辑的表格/段落结构。
    局限：PDF中的矢量层（标注/箭头等）会被pdf2docx压扁为不透明图片，
    含标注层的PDF（如现场照片标注）可能互相遮挡；此时请用 _背景版.docx。
    处理：按单元格宽度缩小字号（参考PDF的字号算法，保持布局不变）。
    """
    import tempfile
    from pdf2docx import Converter

    with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as tmp:
        tmp_path = tmp.name

    t0 = time.time()
    log("  使用 pdf2docx 转换 PDF → DOCX ...")
    cv = Converter(pdf_path)
    cv.convert(tmp_path)
    cv.close()
    t1 = time.time()
    log(f"  [pdf2docx纯转换] {t1 - t0:.2f}s")

    doc = Document(tmp_path)

    # 拆 tab 合并格（恢复被 pdf2docx 误并的列结构 + 底色回填），必须在提取索引前
    _split_tab_cells(doc, pdf_path)

    positions = []
    unique_texts = []
    text_to_id = {}

    for pi, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        if not text or text.startswith("="):
            continue
        if text not in text_to_id:
            idx = len(unique_texts)
            unique_texts.append(text)
            text_to_id[text] = idx
        positions.append(("para", pi, text))

    for ti, table in enumerate(doc.tables):
        for ri, row in enumerate(table.rows):
            for ci, cell in enumerate(row.cells):
                for pi, para in enumerate(cell.paragraphs):
                    text = para.text.strip()
                    if not text or text.startswith("="):
                        continue
                    if text not in text_to_id:
                        idx = len(unique_texts)
                        unique_texts.append(text)
                        text_to_id[text] = idx
                    positions.append(("cell", ti, ri, ci, pi, text))

    t2 = time.time()
    log(f"  [DOCX解析+提取] {t2 - t1:.2f}s")
    log(f"  DOCX发现{len(unique_texts)}条唯一文本（{len(positions)}个位置）")

    new_texts = [t for t in unique_texts if t not in cache]
    if new_texts:
        log(f"  DOCX有{len(new_texts)}条文本缓存未命中，需要另外翻译")
        new_translations = process_pdf_translations(new_texts)
        for text, trans in new_translations.items():
            if trans != text:
                cache[text] = trans
    t3 = time.time()
    log(f"  [DOCX补翻译] {t3 - t2:.2f}s")

    # 边框清洗（必须在译文替换前：用原文文字对齐原 PDF 线条做真值）
    _clean_fake_borders(doc, pdf_path)

    t_mid = time.time()
    log(f"  [边框清洗] {t_mid - t3:.2f}s")

    for pos in positions:
        pos_type = pos[0]
        orig = pos[-1]
        translated = cache.get(orig, orig)
        if translated == orig:
            continue
        if pos_type == "para":
            pi = pos[1]
            _replace_para_text(doc.paragraphs[pi], translated)
        elif pos_type == "cell":
            ti, ri, ci, pi = pos[1:5]
            cell = doc.tables[ti].rows[ri].cells[ci]
            para = cell.paragraphs[pi]
            _replace_para_text_fit(para, translated, cell)

    doc.save(output)
    os.unlink(tmp_path)
    t4 = time.time()
    log(f"  [DOCX替换+保存] {t4 - t_mid:.2f}s")


def create_docx_from_pdf(pdf_path, output, groups=None):
    """
    生成Word翻译版（整页保真背景 + 逐行底色克隆浮动文本框）：
    - 每页用 PyMuPDF 渲染原页为高清PNG作为整页背景（不涂白——底纹/表格线/照片/标注全保留）
    - 每个翻译文本行用独立浮动文本框（behindDoc=0 浮于背景上），
      文本框填充色=该行底色克隆（逐行采样，紫/黄/粉/白自适配，盖住原文字且不突元）
    - 文本继承字号/颜色/粗体（逐行样式）
    背景版不再涂白：视觉与PDF版一致，同时文本可编辑（精修后转PDF无重大样式问题）。
    """
    import io
    from docx import Document
    from docx.shared import Pt, Mm, Inches
    from docx.oxml.ns import qn, nsdecls
    from docx.oxml import parse_xml
    from lxml import etree

    pdf = fitz.open(pdf_path)
    page_w_pt = pdf[0].rect.width
    page_h_pt = pdf[0].rect.height

    # 提取文字组（与PDF流程相同的分组逻辑；从主流程传入 groups 时直接复用，避免重新解析）
    if groups is None:
        groups, unique_texts, text_to_id = extract_texts_from_pdf(pdf)
    col_map, col_max_right = _build_col_map(groups, page_w_pt)

    # 创建文档并设置页面尺寸 = PDF页面
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Mm(page_w_pt / 72 * 25.4)
    sec.page_height = Mm(page_h_pt / 72 * 25.4)
    sec.top_margin = sec.bottom_margin = sec.left_margin = sec.right_margin = Mm(0)

    # 每页分组
    pages = {}
    for g in groups:
        pages.setdefault(g["page"], []).append(g)

    drawing_id = 100  # 从100开始，避免与python-docx自动生成的docPr id冲突
    for page_idx in range(len(pdf)):
        # 逐页尺寸：页面尺寸变化时新建 section（混合纸张 PDF）；否则沿用分页符
        cur_w_pt = pdf[page_idx].rect.width
        cur_h_pt = pdf[page_idx].rect.height
        if page_idx > 0:
            prev_w_pt = pdf[page_idx - 1].rect.width
            prev_h_pt = pdf[page_idx - 1].rect.height
            if abs(cur_w_pt - prev_w_pt) > 1 or abs(cur_h_pt - prev_h_pt) > 1:
                from docx.enum.section import WD_SECTION
                s = doc.add_section(WD_SECTION.NEW_PAGE)
                s.page_width = Mm(cur_w_pt / 72 * 25.4)
                s.page_height = Mm(cur_h_pt / 72 * 25.4)
                s.top_margin = s.bottom_margin = s.left_margin = s.right_margin = Mm(0)
            else:
                doc.add_page_break()
        # 每页一个锚定段落：本页所有浮动对象（背景图+文本框）锚定在同段落，
        # 段落流只有一行空段，避免多段排布撑出多余页面、浮动对象跑错页
        ap = doc.add_paragraph()
        ar = ap.add_run()
        # 背景图：像素级"底色克隆涂白"（替换文本区像素为采样底色；紫/黄/粉/白自适配，
        # 不产生 draw_rect 多边形遮盖的伪影；照片上标注框涂白）
        pm2 = pdf[page_idx].get_pixmap(matrix=fitz.Matrix(2, 2), colorspace=fitz.csRGB)
        bg_png = _make_cleaned_bg(pdf[page_idx], page_idx, pages.get(page_idx, []), pm2)
        _add_bg_image(doc, bg_png, cur_w_pt, cur_h_pt, drawing_id, ar)
        drawing_id += 1
        # 该页翻译文字文本框（每组一框：充分利用单元格/右邻空白，透明填充 + autoFit 防裁字）
        pg_groups = pages.get(page_idx, [])
        rn_map = {}
        gs_sorted = sorted(pg_groups, key=lambda x: x["rect"].x0)
        for i, g in enumerate(gs_sorted):
            r = g["rect"]
            nb = None
            for j in range(i + 1, len(gs_sorted)):
                r2 = gs_sorted[j]["rect"]
                ov_y = min(r.y1, r2.y1) - max(r.y0, r2.y0)
                if r2.x0 >= r.x1 - 4 and ov_y > min(r.height, r2.height) * 0.35:
                    nb = r2.x0
                    break
            rn_map[id(g)] = nb
        for g in pg_groups:
            trans = cache.get(g["text"], g["text"])
            if not trans or trans == g["text"]:
                continue
            _add_group_textbox(
                doc, trans, g, cur_w_pt, cur_h_pt, pdf[page_idx], pm2, drawing_id, ar,
                col_map=col_map, col_max_right=col_max_right, right_limit=rn_map.get(id(g)),
            )
            drawing_id += 1

    pdf.close()
    doc.save(output)


def _add_group_textbox(doc, text, group, page_w_pt, page_h_pt, page, pm, did, run, col_map=None, col_max_right=None, right_limit=None):
    """每组一个浮动文本框：框宽充分利用单元格/右邻空白，透明无边框 + 关闭 Word 中西文自动加宽 + spAutoFit，
    彻底消除末尾吞字与末行下半截被削平。"""
    import math
    from docx.oxml.ns import qn, nsdecls
    from docx.oxml import parse_xml

    rect = group["rect"]
    fontsize = group["fontsize"] or 10
    group_w = rect.width
    group_h = rect.height
    container = group.get("container")
    if container is not None and container.x1 > rect.x0 + 4:
        avail_x1 = min(container.x1 - 1.0, page_w_pt)
    elif right_limit is not None:
        avail_x1 = min(right_limit - 1.5, page_w_pt)
    else:
        col_r = col_max_right.get(col_map.get(rect.x0, 1), rect.x1) if (col_map and col_max_right) else rect.x1
        avail_x1 = min(max(col_r, rect.x1 + 16), page_w_pt - 8)
    box_w = min(max(group_w + 3, avail_x1 - rect.x0 + 1), page_w_pt - rect.x0 + 1)
    _, _, wfont, fobj = _resolve_target_font()

    # 字号适配：width_limit（单行需要缩行宽）与 height_limit（行数×行高 ≤ 框高）
    def est_lines(fs):
        segs = text.split("\n") if text else [""]
        total_n = 0
        max_tw = 0.0
        for seg in segs:
            tw = _measure_text_width(seg, fs, font_obj=fobj)
            max_tw = max(max_tw, tw)
            total_n += max(1, math.ceil(tw / max(box_w - 2, 1)))
        return max(1, total_n), max_tw

    fs = fontsize
    while fs >= 5:
        n, tw = est_lines(fs)
        # 单行优先：能单行且行高≤框高即用
        if n == 1 and fs * 1.32 <= group_h + 2:
            break
        if fs * 1.32 <= group_h + 2 and tw <= box_w - 2:
            break
        fs -= 0.5
        if fs < 8:
            break
    # 兜底：8pt 以下继续适配高度为主
    while fs >= 5:
        n, tw = est_lines(fs)
        if n * fs * 1.32 <= group_h + 2:
            break
        fs -= 0.5
    fs = max(fs, 5)
    n_final, tw_final = est_lines(fs)

    # 框几何：左上角=组rect左上-1pt（覆盖原文区），高=组高+2（至少单行高）
    EMU = 12700
    x_emu = int((rect.x0 - 1) * EMU)
    y_emu = int((rect.y0 - 1) * EMU)
    w_emu = int(box_w * EMU)
    h_emu = int(max(group_h + 2, n_final * fs * 1.32 + 1) * EMU)

    # 底色：框=原文区，底色克隆（照片上标注（与图相交）→ 白）
    on_image = False
    try:
        _p_rot = page.rotation_matrix if page.rotation else None
        for im in page.get_images(full=True):
            for ir in page.get_image_rects(im[0]):
                if _p_rot:
                    ir = ir * _p_rot
                if (rect.x0 < ir.x1 and rect.x1 > ir.x0 and
                        rect.y0 < ir.y1 and rect.y1 > ir.y0):
                    on_image = True
                    break
    except Exception:
        on_image = False
    bg = (1, 1, 1)
    if not on_image and pm is not None:
        bg = _sample_bg_color_pm(pm, rect)
    bg_hex = "{:02X}{:02X}{:02X}".format(
        int(round(bg[0] * 255)), int(round(bg[1] * 255)), int(round(bg[2] * 255)))

    # 样式（组级颜色/粗体）
    c = group.get("color")
    color_hex = "{:06X}".format(c & 0xFFFFFF) if c is not None else "000000"
    bold = '<w:b/>' if (group.get("flags", 0) or 0) & 16 != 0 else ''

    tb_xml = (
        '<w:drawing {ns}>'
        '<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
        'relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
        '<wp:simplePos x="0" y="0"/>'
        '<wp:positionH relativeFrom="page"><wp:posOffset>{x}</wp:posOffset></wp:positionH>'
        '<wp:positionV relativeFrom="page"><wp:posOffset>{y}</wp:posOffset></wp:positionV>'
        '<wp:extent cx="{w}" cy="{h}"/>'
        '<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        '<wp:wrapNone/>'
        '<wp:docPr id="{did}" name="TextBox {did}"/>'
        '<wp:cNvGraphicFramePr/>'
        '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
        '<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr>'
        '<a:xfrm><a:off x="0" y="0"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        '<a:noFill/>'
        '<a:ln w="0"><a:noFill/></a:ln>'
        '</wps:spPr>'
        '<wps:txbx><w:txbxContent>'
        '<w:p><w:pPr>'
        '<w:autoSpaceDE w:val="0"/><w:autoSpaceDN w:val="0"/>'
        '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>'
        '<w:jc w:val="left"/></w:pPr>'
        '<w:r><w:rPr><w:rFonts w:ascii="{font_name}" w:hAnsi="{font_name}" w:eastAsia="{font_name}" w:cs="{font_name}"/>'
        '<w:sz w:val="{sz}"/>'
        '<w:color w:val="{color}"/>{bold}</w:rPr>'
        '{text}'
        '</w:r>'
        '</w:p>'
        '</w:txbxContent></wps:txbx>'
        '<wps:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"><a:spAutoFit/></wps:bodyPr>'
        '</wps:wsp></a:graphicData></a:graphic>'
        '</wp:anchor>'
        '</w:drawing>'
    ).format(
        ns=nsdecls("wp", "a", "w") + ' xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"',
        x=x_emu, y=y_emu, w=w_emu, h=h_emu, did=did,
        sz=int(fs * 2), bold=bold, color=color_hex, bg=bg_hex,
        font_name=escape(wfont),
        text=_text_br(escape(text)),
    )

    # 关键：w:drawing 必须放在 w:r 内（w:p > w:r > w:drawing）
    run._r.append(parse_xml(tb_xml))


def _text_br(escaped_text):
    """转义后的文本转 XML 片段：\n → <w:br/>（Word 文本框内换行）"""
    if "\n" not in escaped_text:
        return f'<w:t xml:space="preserve">{escaped_text}</w:t>'
    return "<w:br/>".join(
        f'<w:t xml:space="preserve">{p}</w:t>' for p in escaped_text.split("\n"))


def _sample_bg_color_pm(pm, rect, zoom=2.0):
    """与 apply_translations_to_pdf 统一的"行主体带"采样（避免循环内重复实现）——
    取 rect 内部带（y0+1.5pt ~ y1-1.5pt）非近黑像素众数，
    避免下缘条带扫入下一格底纹（如 7年6个月/静电5个月 紫格文字贴下格黄底）；
    主体带无效时退回上缘带（y0-0.3 ~ y0+1.5pt）；量化24档聚众数，倾向白时返回白。"""
    try:
        from PIL import Image
        import numpy as np
        img = Image.frombytes("RGB", (pm.width, pm.height), pm.samples)

        def _band(y0pt, y1pt):
            x0 = max(int(rect.x0 * zoom) - 6, 0)
            x1 = min(int(rect.x1 * zoom) + 6, pm.width)
            y0 = int(y0pt * zoom)
            y1 = int(y1pt * zoom)
            if y0 < 0 or y1 > pm.height or y1 <= y0 or x1 <= x0:
                return None
            arr = np.asarray(img.crop((x0, y0, x1, y1))).astype(np.int32)
            quant = arr // 24 * 24
            colors, counts = np.unique(quant.reshape(-1, 3), axis=0, return_counts=True)
            order = counts.argsort()[::-1]
            for idx in order:
                r_, g_, b_ = colors[idx]
                if r_ + g_ + b_ < 150:
                    continue
                top = colors[idx]
                n_top = counts[idx]
                if n_top > counts.sum() * 0.25:
                    mask = (quant == top).all(axis=2)
                    avg = arr[mask].mean(axis=0)
                    return tuple(float(v) / 255.0 for v in avg)
            return None

        main = _band(rect.y0 + 1.5, rect.y1 - 1.5)
        if main is not None:
            return main
        fallback = _band(rect.y0 - 0.3, rect.y0 + 1.5)
        if fallback is not None:
            return fallback
        return (1, 1, 1)
    except Exception:
        return (1, 1, 1)


def _make_cleaned_bg(pdf_page, page_idx, groups, pm2, zoom=150 / 72):
    """像素级"底色克隆涂白"的背景PNG：
    渲染原页150dpi → 对每个文本行区域，用采样底色（紫/黄/粉/白）替换其像素；
    照片上的标注行（与图片相交）→ 涂白（标注框通常白底）。
    不产生 draw_rect 多边形遮盖的伪影（跨线/跨底色），表格线不受影响。
    返回 PNG bytes。"""
    import io
    from PIL import Image
    import numpy as np

    pix = pdf_page.get_pixmap(dpi=150)
    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    arr = np.asarray(img).copy()
    _bg_rot = pdf_page.rotation_matrix if pdf_page.rotation else None

    for g in groups:
        for row in g["rows"]:
            r = row["rect"]
            # 未翻译行（译文==原文，如"直接"/"有"/"TBM-KY"）保留原文，不涂白
            if cache.get(g["text"], g["text"]) == g["text"]:
                continue
            # 判定是否在照片上
            on_image = False
            try:
                for im in pdf_page.get_images(full=True):
                    for ir in pdf_page.get_image_rects(im[0]):
                        if _bg_rot:
                            ir = ir * _bg_rot
                        if (r.x0 < ir.x1 and r.x1 > ir.x0 and
                                r.y0 < ir.y1 and r.y1 > ir.y0):
                            on_image = True
                            break
            except Exception:
                on_image = False
            if on_image:
                bg = (255, 255, 255)
            else:
                bg = _sample_bg_color_pm(pm2, r)
                bg = tuple(int(round(v * 255)) for v in bg)
            # 像素区域：与 PDF 版统一（横扩0.5pt、纵内缩0.25pt）
            cx0, cy0, cx1, cy1 = _cover_rect_pad(r)
            x0 = max(int(cx0 * zoom), 0)
            x1 = min(int(cx1 * zoom), arr.shape[1])
            y0 = max(int(cy0 * zoom), 0)
            y1 = min(int(cy1 * zoom), arr.shape[0])
            if x0 < x1 and y0 < y1:
                arr[y0:y1, x0:x1, :] = bg

    out_img = Image.fromarray(arr)
    buf = io.BytesIO()
    out_img.save(buf, format="PNG")
    return buf.getvalue()


def _add_bg_image(doc, pixmap, page_w_pt, page_h_pt, did, run):
    """把渲染的页面PNG作为整页浮动背景图（behindDoc=1，置于文字下方），锚定到传入run
    （与译文文本框共用同一锚定段落，避免背景/文字锚点不同导致跨页漂移）"""
    import io
    from docx.shared import Inches
    from docx.oxml.ns import qn, nsdecls
    from docx.oxml import parse_xml
    from lxml import etree

    run.add_picture(io.BytesIO(pixmap),
                    width=Inches(page_w_pt / 72), height=Inches(page_h_pt / 72))
    inline = run._r.find(qn("w:drawing") + "/" + qn("wp:inline"))
    if inline is None:
        return
    graphic = inline.find(qn("a:graphic"))
    cx = inline.find(qn("wp:extent")).get("cx")
    cy = inline.find(qn("wp:extent")).get("cy")
    docPr = inline.find(qn("wp:docPr"))
    did_attr = docPr.get("id")
    dname = docPr.get("name")

    anchor_xml = (
        '<wp:anchor {ns} distT="0" distB="0" distL="0" distR="0" simplePos="0" '
        'relativeHeight="0" behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1">'
        '<wp:simplePos x="0" y="0"/>'
        '<wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>'
        '<wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>'
        '<wp:extent cx="{cx}" cy="{cy}"/>'
        '<wp:effectExtent l="0" t="0" r="0" b="0"/>'   # ← 补上
        '<wp:wrapNone/>'
        '<wp:docPr id="{did}" name="{name}"/>'
        '<wp:cNvGraphicFramePr/>{graphic}</wp:anchor>'
    ).format(ns=nsdecls("wp", "a"), cx=cx, cy=cy, did=did_attr, name=dname,
             graphic=etree.tostring(graphic, encoding="unicode"))
    anchor = parse_xml(anchor_xml)
    inline.getparent().replace(inline, anchor)


def _add_translation_textbox(doc, text, group, page_w_pt, did):
    """把翻译文本放入绝对定位的浮动文本框（无边框无填充，继承字号/颜色/粗体）"""
    from docx.oxml.ns import qn, nsdecls
    from docx.oxml import parse_xml

    rect = group["rect"]
    fontsize = group["fontsize"]
    if fontsize <= 0:
        fontsize = 10

    # 文本框宽度：组宽 + 余量（不超页面）
    box_w = min(rect.width * 2 + 20, page_w_pt - rect.x0)
    # 字号：单行优先缩字号，使翻译文本能放入框宽（参考PDF算法）
    fs = fontsize
    while fs >= 5:
        tw = fitz.get_text_length(text, fontname="china-s", fontsize=fs)
        if tw <= box_w:
            break
        fs -= 0.5
    fs = max(fs, 5)
    # 估算所需高度
    est_lines = max(1, int(fitz.get_text_length(text, fontname="china-s", fontsize=fs) / box_w) + 1)
    box_h = max(rect.height, est_lines * fs * 1.3 + 4)

    # 颜色
    color_hex = "000000"
    if group.get("color") is not None:
        c = group["color"]
        color_hex = "{:06X}".format(c & 0xFFFFFF)
    bold = '<w:b/>' if (group.get("flags", 0) & 16) != 0 else ''

    EMU = 12700
    x_emu = int(rect.x0 * EMU)
    y_emu = int(rect.y0 * EMU)
    w_emu = int(box_w * EMU)
    h_emu = int(box_h * EMU)

    tb_xml = (
        '<w:drawing {ns}>'
        '<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
        'relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
        '<wp:simplePos x="0" y="0"/>'
        '<wp:positionH relativeFrom="page"><wp:posOffset>{x}</wp:posOffset></wp:positionH>'
        '<wp:positionV relativeFrom="page"><wp:posOffset>{y}</wp:posOffset></wp:positionV>'
        '<wp:extent cx="{w}" cy="{h}"/>'
        '<wp:effectExtent l="0" t="0" r="0" b="0"/>'          # ← 补上
        '<wp:wrapNone/>'
        '<wp:docPr id="{did}" name="TextBox {did}"/>'
        '<wp:cNvGraphicFramePr/>'
        '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
        '<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr>'
        '<a:xfrm><a:off x="0" y="0"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'  # ← off 改为 0,0
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        '<a:noFill/>'                                            # ← 补上形状填充
        '<a:ln w="0"><a:noFill/></a:ln>'
        '</wps:spPr>'
        '<wps:txbx><w:txbxContent>'
        '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
        '<w:r><w:rPr><w:rFonts w:ascii="MS Mincho" w:eastAsia="MS Mincho"/>'
        '<w:color w:val="{color}"/><w:sz w:val="{sz}"/>{bold}</w:rPr>'
        '<w:t xml:space="preserve">{text}</w:t></w:r>'
        '</w:p>'
        '</w:txbxContent></wps:txbx>'
        '<wps:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"/>'
        '</wps:wsp></a:graphicData></a:graphic>'
        '</wp:anchor>'
        '</w:drawing>'
    ).format(
        ns=nsdecls("wp", "a", "w") + ' xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"',
        x=x_emu, y=y_emu, w=w_emu, h=h_emu, did=did,
        sz=int(fs * 2), bold=bold, color=color_hex,
        text=escape(text)
    )

    p = doc.add_paragraph()
    run = p.add_run()
    # 关键：w:drawing 必须放在 w:r 内（w:p > w:r > w:drawing），
    # 直接 append 到 w:p 是非法层级，Word 打开会报错
    run._r.append(parse_xml(tb_xml))


def _unset_fixed_row_height(doc):
    """表格固定行高(exact)改为自动(atLeast)，避免翻译文本被截断"""
    from docx.oxml.ns import qn
    for table in doc.tables:
        for tr in table._tbl.findall(qn('w:tr')):
            trPr = tr.find(qn('w:trPr'))
            if trPr is not None:
                trH = trPr.find(qn('w:trHeight'))
                if trH is not None and trH.get(qn('w:hRule')) == 'exact':
                    trH.set(qn('w:hRule'), 'atLeast')


def _replace_para_text_fit(para, new_text, cell):
    """替换段落文本，并按单元格宽度缩小字号（参考PDF的字号算法）"""
    width_pt = cell.width / 12700 if cell.width else 100
    _replace_para_text(para, new_text)

    if not para.runs:
        return
    orig_size = para.runs[0].font.size.pt if para.runs[0].font.size else 11
    if orig_size <= 0:
        orig_size = 11

    _, _, _, fobj = _resolve_target_font()
    fs = orig_size
    while fs >= 5:
        tw = _measure_text_width(new_text, fs, font_obj=fobj)
        if tw <= width_pt * 1.2 or width_pt <= 0:
            break
        fs -= 0.5
    fs = max(fs, 5)

    for run in para.runs:
        if run.text:
            run.font.size = Pt(fs)


def _split_like_lines(new_text, orig_lines):
    """按原文各行长度比例，把新文本切分成相同行数（重建 w:br 行结构，保住布局）"""
    n = len(orig_lines)
    if n <= 1 or not new_text:
        return new_text
    weights = [max(len(s.strip()), 1) for s in orig_lines]
    total = sum(weights)
    L = len(new_text)
    parts = []
    pos = 0
    acc = 0
    for i in range(n):
        acc += weights[i]
        if i == n - 1:
            parts.append(new_text[pos:])
            break
        target = int(round(L * acc / total))
        if target <= pos:
            parts.append("")
            continue
        if target >= L:
            parts.append(new_text[pos:])
            pos = L
            continue
        # 切点微调：优先空格（丢弃）或标点（归前行），找不到就按比例硬切
        cut = target
        for d in range(0, 6):
            cands = (target,) if d == 0 else (target - d, target + d)
            hit_c = None
            for cand in cands:
                if pos < cand < L and new_text[cand] in " ，。、；：！？,.;:!?":
                    hit_c = cand
                    break
            if hit_c is not None:
                cut = hit_c if new_text[hit_c] == " " else hit_c + 1
                break
        if cut <= pos:
            cut = target
        parts.append(new_text[pos:cut])
        pos = cut
    return "\n".join(parts)


def _replace_para_text(para, new_text):
    """替换段落文本，保留第一个run的样式。
    原文含软换行（w:br → '\\n'）时保行数重建：模型译文常把 '\\n' 丢成空格，
    导致段落少行、其后整个文档错位（静電群馬段[2]整体上移 11.6pt 的根因）。"""
    if para.runs:
        orig_lines = para.text.split("\n")
        if len(orig_lines) > 1 and len(new_text.split("\n")) != len(orig_lines):
            new_text = _split_like_lines(new_text.replace("\n", " "), orig_lines)
        para.runs[0].text = new_text
        for run in para.runs[1:]:
            run.text = ""
    else:
        para.text = new_text


def process_pdf_translations(unique_texts):

    log(f"\n发现 {len(unique_texts)} 条PDF文本需要翻译（缓存未命中）")

    # 保护数字范围模式（如 "2-5 页" → 先翻译"页"，翻译后拼回"2-5"）
    # 避免LLM把 "2-5" 翻译成 "25"（丢失连字符）
    range_restore = {}
    protected_texts = list(unique_texts)
    range_pat = re.compile(r'^(\d+)[-－](\d+)\s+(.+)$')

    for idx, text in enumerate(unique_texts):
        m = range_pat.match(text)
        if m:
            prefix = m.group(1) + "-" + m.group(2)
            suffix = m.group(3)
            if suffix.strip():
                range_restore[idx] = prefix
                protected_texts[idx] = suffix  # 只把"页"送给LLM翻译

    id_to_translation = {}

    # 页码/纯符号/纯数字类文本（如 "(1/2)"、"2009-1-1"）不送 LLM：
    # 模型会忽略或省略这类项，导致同批后续译文整体前移错位（已实测复现），直接原样保留
    symbol_re = re.compile(r'^[\s\d\W_]+$')

    # 两阶段：先收集批次，再统一发送（便于打印 [i/N] 进度）
    batch = []
    current_chars = 0
    batches = []
    singles = []
    for idx, text in enumerate(protected_texts):
        if not text.strip():
            continue
        if symbol_re.match(text):
            id_to_translation[idx] = text
            continue
        if len(text) > SINGLE_TEXT_THRESHOLD:
            singles.append(idx)
            continue
        if current_chars + len(text) > MAX_BATCH_CHARS:
            batches.append(batch)
            batch = []
            current_chars = 0
        batch.append((idx, text))
        current_chars += len(text)
    if batch:
        batches.append(batch)

    total = len(batches) + len(singles)
    for i, b in enumerate(batches, 1):
        log(f"  [{i}/{total}] 发送批次: {len(b)}条")
        result = qwen_translate_batch(b, TARGET_LANG)
        id_to_translation.update(result)
    for i, idx in enumerate(singles, len(batches) + 1):
        log(f"  [{i}/{total}] 长文本单独翻译 [{idx}]")
        id_to_translation[idx] = qwen_translate(protected_texts[idx], TARGET_LANG)

    # 恢复被保护的数字范围
    for idx, prefix in range_restore.items():
        if idx in id_to_translation:
            id_to_translation[idx] = prefix + " " + id_to_translation[idx]

    # 统一缓存 key：原文 → 译文（与 Excel/Word/PPT 流程一致，便于 pdf2docx 版复用）
    return {text: id_to_translation.get(idx, text) for idx, text in enumerate(unique_texts)}

# ==========================
# 主流程
# ==========================
def get_files(folder):

    supported = [".xlsx",".xlsm",".xls",".docx",".pptx",".doc",".ppt",".pdf"]
    files = []

    for filename in os.listdir(folder):

        filepath = os.path.join(folder,filename)

        if os.path.isfile(filepath):

            ext = os.path.splitext(filename)[1].lower()

            if ext in supported:
                files.append(filepath)

    return files

def translate_worker():

    global last_lang
    global istranslating

    _VLM_SUPPORT_CACHE.clear()
    if TARGET_LANG != last_lang:
        cache.clear()
        last_lang = TARGET_LANG

    had_err = False
    try:
        if SOURCE_TYPE=="file":
            process_single_file(SOURCE_PATH)

        elif SOURCE_TYPE=="folder":

            files = get_files(SOURCE_PATH)
            total=len(files)
            log(f"发现{total}个文件")

            for index,file in enumerate(files):

                log(f"[{index+1}/{total}]")
                process_single_file(file)

        log("全部任务完成")

    except Exception as e:
        had_err = True
        log("程序异常:"+str(e))

    finally: 
        istranslating = False
        _reset_gui_after_translate(had_err)

def process_single_file(file_path):

    cells_to_translate = []
    unique_texts = []
    text_to_id = {}

    start_time = time.time()

    log("="*40)

    log(f"开始处理:{file_path}")

    folder = os.path.dirname(file_path)

    filename = os.path.basename(file_path)

    name, ext = os.path.splitext(filename)

    ext = ext.lower()

    try:
        # ===========================
        # Excel
        # ===========================
        if ext in [".xlsx",".xlsm",".xls"]:

            log("检测到Excel文件")
            final_output = os.path.join(folder, f"{name}_{TARGET_LANG}{ext}")
            app = xw.App(visible=False, add_book=False)
            is_repaired = False
            temp_repaired = None

            try:
                try:
                    wb = app.books.open(file_path, update_links=False)
                    log("✅ 文件正常打开，开始翻译...")
                    is_repaired = False
                except Exception:
                    log("⚠️ 正常打开失败，尝试修复...")
                    temp_repaired = os.path.join(folder, f"{name}_temp_repaired{ext}")
                    if os.path.exists(temp_repaired):
                        os.remove(temp_repaired)
                    try:
                        wb = app.api.Workbooks.Open(
                            os.path.normpath(file_path),
                            UpdateLinks=False,
                            CorruptLoad=1
                        )
                        wb.SaveAs(os.path.normpath(temp_repaired))
                        wb.Close(SaveChanges=False)
                        app.quit()
                        time.sleep(0.5)
                        app = xw.App(visible=False, add_book=False)
                        wb = app.books.open(temp_repaired, update_links=False)
                        is_repaired = True
                        log("✅ 修复成功，使用修复后的临时文件")
                    except Exception as repair_err:
                        log(f"❌ 修复过程中出错: {repair_err}")
                        raise

                translation_map = process_excel(wb)
                # 只缓存成功翻译（译文为空/与原文相同不缓存——防止失败结果被永久缓存）
                cache.update({k: v for k, v in translation_map.items() if v and v != k})

                if is_repaired:
                    wb.api.SaveAs(os.path.normpath(final_output))
                    wb.close()
                    app.quit()
                    time.sleep(0.5)
                    if os.path.exists(temp_repaired):
                        os.remove(temp_repaired)
                        log("🗑️ 已删除临时修复文件")
                else:
                    wb.api.SaveAs(os.path.normpath(final_output))
                    wb.close()
                    app.quit()

                log(f"✅ 翻译完成，输出文件：{final_output}")

            except Exception as e:
                log(f"❌ 处理过程中出错: {e}")
                try:
                    app.quit()
                except:
                    pass
                exit(1)

            output_file = os.path.join(
                folder,
                name+"_"+TARGET_LANG+ext
            )

        # ===========================
        # Word&PPT（含旧格式 .doc/.ppt 先转新格式）
        # ===========================
        elif ext in ['.docx', '.pptx', '.doc', '.ppt']:

            work_file = file_path
            legacy_tmp = None
            if ext in ['.doc', '.ppt']:
                log(f"检测到旧格式{ext}文件，尝试用 Office 转换为新格式...")
                try:
                    legacy_tmp = _convert_legacy_office(file_path)
                    work_file = legacy_tmp
                    log("✅ 旧格式转换成功，继续翻译")
                except Exception as conv_err:
                    log(f"❌ 旧格式转换失败: {conv_err}")
                    log("   可能原因：本机未安装 Office / 文件损坏 / 文件被占用；"
                        "请手动另存为 .docx 或 .pptx 后重试")
                    return

            new_ext = os.path.splitext(work_file)[1].lower()
            NEW_FILE = os.path.join(folder, f"{name}_{TARGET_LANG}{new_ext}")
            shutil.copy2(work_file, NEW_FILE)
            
            os.chmod(
                NEW_FILE,
                stat.S_IWRITE
            )
            try:

                if new_ext == '.docx':
                    log("检测到Word文件")
                    doc = Document(NEW_FILE)

                    texts_to_translate, unique_texts, text_to_id = extract_texts_from_docx(doc)

                    apply_func = apply_translations_to_docx
                    save_func = lambda: doc.save(NEW_FILE)

                else:
                    log("检测到PPT文件")
                    prs = Presentation(NEW_FILE)

                    texts_to_translate, unique_texts, text_to_id = extract_texts_from_pptx(prs)

                    apply_func = apply_translations_to_pptx
                    save_func = lambda: prs.save(NEW_FILE)

                translation_map = process_translations(unique_texts, text_to_id)
                # 只缓存成功翻译（译文为空/与原文相同不缓存——防止失败结果被永久缓存）
                cache.update({k: v for k, v in translation_map.items() if v and v != k})

                apply_func(texts_to_translate, translation_map)

                save_func()

                log(f"✅ 翻译完成，输出文件：{NEW_FILE}")

            except Exception as e:
                log(f"❌ 处理过程中出错: {e}")
                exit(1)
            finally:
                if legacy_tmp and os.path.exists(legacy_tmp):
                    try:
                        os.remove(legacy_tmp)
                    except Exception:
                        pass

        # ===========================
        # PDF
        # ===========================
        elif ext == '.pdf':

            log("检测到PDF文件")
            pdf = fitz.open(file_path)

            # 逐页分流：native（有文本层）/ scanned（无文本+大图覆盖）
            scan_pages = set()
            for p in pdf:
                chars = len(p.get_text().strip())
                area = p.rect.width * p.rect.height
                img_area = 0.0
                for im in p.get_images(full=True):
                    for r in p.get_image_rects(im[0]):
                        img_area = max(img_area, r.width * r.height)
                if chars < 20 and area > 0 and img_area > area * 0.5:
                    scan_pages.add(p.number)
                elif _has_unreliable_ocr_layer(p, img_area, area):
                    scan_pages.add(p.number)
                    log(f"⚠️ 第 {p.number + 1} 页检测到扫描件自带隐藏OCR文字层（常含乱码/漏字），已自动切换本地OCR重识别")
            if FORCE_OCR and len(pdf) > 0:
                scan_pages = set(range(len(pdf)))
                log("⚠️ 已开启强制OCR识别：忽略文字层，按扫描件处理（仅输出 PDF/背景版）")
            all_scanned = bool(scan_pages) and len(scan_pages) == len(pdf)

            t0 = time.time()
            if all_scanned:
                log("⚠️ 全页为扫描图，需图片转文字，启用 OCR 引擎...")
                log("⚠️ 识别精度取决于图片质量，可能发生各种识别错误。建议使用原始PDF或Word、excel等类型的源文件进行翻译")
                groups, unique_texts, text_to_id = extract_texts_from_scanned_pdf(pdf, dpi=250, pages=scan_pages)
                t1 = time.time()
                log(f"  [扫描版OCR分析] {t1 - t0:.2f}s，识别 {len(groups)} 组")
            elif scan_pages:
                log(f"⚠️ 混合PDF（{len(scan_pages)}/{len(pdf)} 页为扫描图），逐页分流处理...")
                groups, unique_texts, text_to_id = extract_texts_from_pdf(pdf)
                g_ocr, u_ocr, t_ocr = extract_texts_from_scanned_pdf(pdf, dpi=250, pages=scan_pages)
                groups = groups + g_ocr
                # 合并后重建唯一映射（去重）
                unique_texts = []
                text_to_id = {}
                for g in groups:
                    t = g["text"]
                    if t not in text_to_id:
                        text_to_id[t] = len(unique_texts)
                        unique_texts.append(t)
                    g["id"] = text_to_id[t]
                t1 = time.time()
                log(f"  [混合分析] OCR识别 {len(g_ocr)} 组，合计 {len(unique_texts)} 条唯一文本（{t1 - t0:.2f}s）")
            else:
                groups, unique_texts, text_to_id = extract_texts_from_pdf(pdf)
                t1 = time.time()
                log(f"  [PDF分析] {t1 - t0:.2f}s")

            if not groups:
                log("⚠️ 未识别到可翻译文本，跳过该文件")
                pdf.close()
                return

            miss = [t for t in unique_texts if t not in cache]
            hit_count = len(unique_texts) - len(miss)
            log(f"  PDF文本组：{len(unique_texts)}, Cache命中：{hit_count}，未命中：{len(miss)}")
            if miss:
                new_trans = process_pdf_translations(miss)
                # 只缓存成功翻译（译文为空/与原文相同不缓存——防止失败结果被永久缓存）
                cache.update({k: v for k, v in new_trans.items() if v and v != k})
            translation_map = {t: cache.get(t, t) for t in unique_texts}

            t2 = time.time()
            log(f"  [翻译/命中合并] {t2 - t1:.2f}s")
            apply_translations_to_pdf(pdf, groups, translation_map,
                                      scanned_pages=scan_pages if scan_pages else None)

            pdf_output = os.path.join(folder, name+"_"+TARGET_LANG+".pdf")
            pdf.save(pdf_output)
            pdf.close()
            t3 = time.time()
            log(f"  [PDF写回] {t3 - t2:.2f}s")

            docx_output = os.path.join(folder, name+"_"+TARGET_LANG+".docx")
            if all_scanned:
                log("确认无文本层/可编辑内容，跳过word转换，直接生成背景版DOCX")
            else:
                create_docx_pdf2docx(file_path, docx_output)
            t4 = time.time()
            log(f"  [pdf2docx转Word] {t4 - t3:.2f}s")
            docx_bg_output = os.path.join(folder, name+"_"+TARGET_LANG+"_背景版.docx")
            create_docx_from_pdf(file_path, docx_bg_output, groups)
            t5 = time.time()
            log(f"  [背景版DOCX] {t5 - t4:.2f}s")
            log("✅ 翻译完成，输出文件：")
            log(f"    {pdf_output}")
            log(f"    {docx_output}")
            log(f"    {docx_bg_output}")

        else:
            log(f"不支持的格式:{ext}")
            return

        cost = time.time()-start_time
        log(f"耗时:{cost:.2f}秒")

    except Exception as e:
        log(f"处理失败:{file_path}")
        log(str(e))

if __name__ == "__main__":

    config = get_user_config()

    if config is None:
        sys.exit(0)

    SOURCE_PATH = config["path"]
    TARGET_LANG = config["lang"]
    SOURCE_TYPE = config["type"]
    log_box = config["log_box"]
