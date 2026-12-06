"""tkinter 图形界面。

界面布局：
- 顶部：文件入口与来源栏，低频 Word 功能收纳到菜单；
- 左侧：正文编辑卡片；右侧：AI 辅助 / 版本历史；
- 设置使用独立窗口，小窗口可切换正文和辅助面板；
- 底部：助手稿保存、剪贴板和文件采集状态。

线程模型：
- tkinter 只能在主线程操作，因此所有网络请求（AI）和 Word COM 读取
  都放入后台线程；
- 后台线程通过 queue.Queue 把结果交回主线程，由 ``after`` 定时轮询；
- 保存与版本操作在本地执行，通常很快，保留在主线程以简化一致性。
"""

from __future__ import annotations

import importlib.util
import logging
import os
import queue
import shutil
import subprocess
import threading
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
import tkinter as tk

from . import __app_name__, __version__
from .ai import AIClient, AIError, AIResult, AI_ACTIONS
from .clipboard import ClipboardMonitor
from .config import (
    AUTOSAVE_INTERVAL_MAX,
    AUTOSAVE_INTERVAL_MIN,
    AppConfig,
    autosave_interval_choices,
)
from .crypto import CipherError, LocalCipher, encryption_status_text
from .docx_watch import (
    STATUS_ERROR as DOCX_STATUS_ERROR,
    STATUS_IDLE as DOCX_STATUS_IDLE,
    STATUS_OK as DOCX_STATUS_OK,
    STATUS_PAUSED as DOCX_STATUS_PAUSED,
    STATUS_READING as DOCX_STATUS_READING,
    STATUS_STALE as DOCX_STATUS_STALE,
    STATUS_WAITING as DOCX_STATUS_WAITING,
    DocxWatchMonitor,
    DocxWatchSnapshot,
    DocxWatchState,
    find_open_docx,
    validate_docx_watch_path,
)
from .wps_backup import WpsBackupSnapshot, WpsBackupWatcher
from .logging_setup import setup_logging
from .paths import resource_path
from .ui_theme import COLORS, configure_workspace_theme
from .sections import detect_sections, section_at_line, section_names
from .storage import (
    DocxDependencyError,
    LoadedDocument,
    StorageError,
    StorageManager,
)
from .utils import (
    DiffRow,
    build_side_by_side_diff,
    describe_text_change,
    format_size,
    normalize_for_compare,
    normalize_newlines,
    now_display,
    sha256_text,
)
from .versions import (
    VersionError,
    VersionManager,
    VersionRecord,
    VersionSnapshot,
)
from .word import (
    ActiveWordDocument,
    WordReaderError,
    read_active_word_document_info,
)
from .word_sync import (
    STATUS_ERROR,
    STATUS_LOCKED,
    STATUS_PAUSED,
    STATUS_WAITING_DOCUMENT,
    STATUS_WAITING_WORD,
    WordDocumentSnapshot,
    WordSyncMonitor,
    WordSyncState,
)


@dataclass
class AIContext:
    """记录发起 AI 请求时的选区，便于稍后准确替换。"""

    start_index: str | None
    end_index: str | None
    source_text: str
    section: str


_SOURCE_LABELS = {
    "autosave": "自动保存",
    "manual": "手动保存",
    "clipboard": "剪贴板",
    "clipboard_before": "替换前快照",
    "word": "Word 读取",
    "word_before": "Word 替换前",
    "word_sync": "Word 后台同步",
    "word_sync_before": "Word 覆盖前",
    "word_sync_recovery": "Word 快照恢复",
    "doc_watch": "文件监视",
    "doc_watch_before": "文件覆盖前",
    "doc_watch_recovery": "文件快照恢复",
    "wps_backup": "WPS 草稿",
    "wps_backup_before": "WPS 草稿覆盖前",
    "import": "文件导入",
    "import_before": "导入前快照",
    "ai": "AI 应用",
    "rollback": "版本回退",
    "rollback_before": "回退前快照",
    "exit": "退出保存",
    "recovery": "启动恢复",
    "unknown": "未知",
}

_PREVIEW_LIMIT = 30_000

# 并排版本对比的参数与配色。
_COMPARE_INLINE_LIMIT = 4000
_COMPARE_RENDER_ROW_LIMIT = 10_000
_COMPARE_MAX_SOURCE_LINES = 30_000
_COMPARE_FONT = ("Microsoft YaHei UI", 10)
_COMPARE_ADD_BG = "#bbf7d0"
_COMPARE_ADD_FG = "#166534"
_COMPARE_DEL_BG = "#fecaca"
_COMPARE_DEL_FG = "#991b1b"
_COMPARE_ADD_CTX_BG = "#f0fdf4"
_COMPARE_DEL_CTX_BG = "#fef2f2"
_COMPARE_GAP_BG = "#f1f5f9"
_COMPARE_LINENO_FG = "#94a3b8"


class PaperAssistantApp:
    """应用主窗口与业务编排。"""

    def __init__(
        self,
        root: tk.Tk,
        config: AppConfig,
        cipher: LocalCipher,
        logger: logging.Logger,
    ) -> None:
        self.root = root
        self.config = config
        self.cipher = cipher
        self.logger = logger

        # 保存/版本对象。若数据目录或加密设置变化，需要用户重启程序。
        self.storage = StorageManager(config, cipher, logger)
        self.versions = VersionManager(config, cipher, logger)
        self.ai_client = AIClient(
            config, logger, log_dir=self.storage.data_dir / "logs"
        )

        # 运行时状态
        self.dirty = False
        self.last_saved_text = ""
        self.last_saved_at = ""
        self.current_version_id = ""
        self._sections = []
        self._suppress_modified = False
        self._closing = False
        self._saving = False
        self._startup_notices: list[str] = []
        self._last_save_problem = ""
        self._import_guard = False
        # 当前编辑内容所属的来源文档名；空串表示未知（旧数据或纯本地输入）。
        self._document_name = ""
        self.version_compare_window = None
        self._autosave_after_id: str | None = None
        self._section_after_id: str | None = None
        self._queue_after_id: str | None = None
        self._preview_after_id: str | None = None
        self._layout_after_id: str | None = None
        self._compact_layout: bool | None = None
        self._compact_page = "editor"
        self._editor_details_open = False
        self._last_status_message = ""
        self.ai_running = False
        self.word_reading = False
        self.last_ai_result: AIResult | None = None
        self.ai_context: AIContext | None = None
        self._result_queue: queue.Queue[tuple[str, object]] = queue.Queue()

        # Word 后台同步状态
        self.word_sync_monitor: WordSyncMonitor | None = None
        self._word_sync_session = 0
        self._word_sync_state: WordSyncState | None = None
        self._word_sync_last_text: str | None = None
        self._word_sync_document_name = ""
        self._word_sync_recovery_meta: dict[str, object] | None = None
        self._word_sync_logged_document = ""

        # 文件监视状态（WPS/任意 docx，只读磁盘文件，不调用 COM）
        self.docx_watch_monitor: DocxWatchMonitor | None = None
        self._docx_watch_session = 0
        self._docx_watch_state: DocxWatchState | None = None
        self._docx_watch_last_text: str | None = None
        self._docx_watch_document_name = ""
        self._docx_watch_recovery_meta: dict[str, object] | None = None
        self._docx_watch_logged_path = ""
        self._docx_watch_pending_snapshot: DocxWatchSnapshot | None = None

        # 实验性 WPS 备份快照监听（默认关闭，失败静默，不参与主路径）
        self.wps_backup_watcher: WpsBackupWatcher | None = None
        self._wps_backup_session = 0
        self._wps_backup_last_time = ""
        self._wps_backup_last_ts = 0.0

        self._build_styles()
        self._build_ui()
        self._bind_events()
        self._load_initial_document()
        self._start_clipboard_monitor()
        self._start_word_sync_monitor()
        self._start_docx_watch_monitor()
        self._update_word_recovery_info()
        self._update_docx_watch_recovery_info()
        self._refresh_versions()
        self._schedule_autosave()
        self._poll_queues()
        if self.config.word_sync_enabled:
            self._set_status(
                "就绪。Word 后台同步已开启，等待已打开的 Word 文档。", "info"
            )
        elif self.config.doc_watch_enabled:
            self._set_status(
                "就绪。文件监视已开启；在 WPS/Word 中修改后按 Ctrl+S 同步。",
                "info",
            )
        else:
            self._set_status(
                "就绪。请从“选择来源”选择 WPS 文件；在 WPS 中保存后读取。",
                "info",
            )

        self.root.after(500, self._show_startup_notices)
        self.logger.info("GUI 初始化完成；版本数量=%d", self.versions.count)

    # ==================================================================
    # 界面构建
    # ==================================================================
    def _build_styles(self) -> None:
        """Apply the shared light workspace theme, respecting Tk's DPI scale."""
        self.theme = configure_workspace_theme(self.root)
        self.ui_font = self.theme.ui
        self.editor_font = self.theme.body
        px = self.theme.px
        self.root.title(f"{self.config.app_name} v{__version__} · 写作工作台")
        try:
            icon_path = resource_path("assets", "paper_assistant.ico")
            if icon_path.exists():
                self.root.iconbitmap(default=str(icon_path))
        except tk.TclError:
            pass
        screen_w = self.root.winfo_screenwidth()
        screen_h = self.root.winfo_screenheight()
        width = min(px(1440), max(600, screen_w - px(64)))
        height = min(px(900), max(480, screen_h - px(64)))
        self.root.minsize(min(px(720), width), min(px(580), height))
        self.root.geometry(
            f"{width}x{height}+{max(0, (screen_w-width)//2)}"
            f"+{max(0, (screen_h-height)//2)}"
        )

    def _build_ui(self) -> None:
        """Compact file header, source context, two reading cards and status."""
        px = self.theme.px
        self.clipboard_enabled_var = tk.BooleanVar(value=self.config.clipboard_enabled)
        self.word_sync_enabled_var = tk.BooleanVar(value=self.config.word_sync_enabled)

        header = ttk.Frame(self.root, padding=(px(18), px(9)))
        header.pack(fill=tk.X)
        header.columnconfigure(1, weight=1)
        ttk.Label(header, text="文", style="Badge.TLabel", font=self.theme.heading).grid(
            row=0, column=0, padx=(0, px(10)))
        brand = ttk.Frame(header)
        brand.grid(row=0, column=1, sticky="w")
        ttk.Label(brand, text=__app_name__, style="Title.TLabel").pack(side=tk.LEFT)
        self.header_subtitle = ttk.Label(brand, text="本地写作工作台", style="Muted.TLabel")
        self.header_subtitle.pack(side=tk.LEFT, padx=(px(16), 0))
        actions = ttk.Frame(header)
        actions.grid(row=0, column=2, sticky="e")
        ttk.Button(actions, text="导入", command=self._import_file,
                   style="Quiet.TButton").pack(side=tk.LEFT, padx=px(3))
        ttk.Button(actions, text="导出", command=self._export_copy,
                   style="Quiet.TButton").pack(side=tk.LEFT, padx=px(3))
        more = ttk.Menubutton(actions, text="更多")
        more.pack(side=tk.LEFT, padx=px(6))
        self.more_menu = tk.Menu(more, tearoff=False)
        more.configure(menu=self.more_menu)
        self.more_menu.add_checkbutton(
            label="监听剪贴板", variable=self.clipboard_enabled_var,
            command=self._on_clipboard_toggle)
        self.word_menu = tk.Menu(self.more_menu, tearoff=False)
        self.word_menu.add_checkbutton(
            label="Word 后台同步（仅 Microsoft Word）",
            variable=self.word_sync_enabled_var, command=self._on_word_sync_toggle)
        self.word_menu.add_command(label="读取 / 重新锁定 Word", command=self._on_word_toolbar_action)
        self.more_menu.add_cascade(label="Microsoft Word", menu=self.word_menu)
        self.more_menu.add_separator()
        self.more_menu.add_command(label="打开数据目录", command=self._open_data_dir)
        self.more_menu.add_command(label="打开版本目录", command=self._open_versions_dir)
        ttk.Button(actions, text="设置", command=self._open_settings).pack(side=tk.LEFT, padx=(px(4), 0))
        ttk.Separator(self.root).pack(fill=tk.X)

        source = ttk.Frame(self.root, padding=(px(18), px(10)))
        source.pack(fill=tk.X)
        source.columnconfigure(0, weight=1)
        self.source_name_var = tk.StringVar(value="未选择来源文件")
        self.source_name_label = ttk.Label(source, textvariable=self.source_name_var,
                                           style="Subheading.TLabel", anchor="w")
        self.source_name_label.grid(row=0, column=0, sticky="ew")
        self.source_hint_var = tk.StringVar(value="选择本地文档，保存后读取；也可直接编辑助手稿。")
        self.source_hint_label = ttk.Label(source, textvariable=self.source_hint_var,
                                           style="Small.TLabel", anchor="w")
        self.source_hint_label.grid(row=1, column=0, sticky="ew", pady=(px(5), 0))
        source_actions = ttk.Frame(source)
        source_actions.grid(row=0, column=1, rowspan=2, sticky="e", padx=(px(12), 0))
        self.source_picker = ttk.Menubutton(source_actions, text="选择来源")
        self.source_picker.pack(side=tk.LEFT, padx=(0, px(8)))
        source_menu = tk.Menu(self.source_picker, tearoff=False)
        source_menu.add_command(label="选择 WPS / Word 文件…", command=self._choose_docx_watch_file)
        source_menu.add_command(label="尝试识别 WPS 文档…", command=self._on_docx_watch_detect)
        source_menu.add_separator()
        source_menu.add_command(label="查看来源详情", command=self._show_source_details)
        self.source_picker.configure(menu=source_menu)
        # Retain the actual button: the watcher updates its text and state.
        self.docx_watch_button = ttk.Button(
            source_actions, text="开始监视", command=self._on_docx_watch_toolbar_action)
        self.docx_watch_button.pack(side=tk.LEFT, padx=(0, px(12)))
        self.security_label = ttk.Label(
            source_actions, text="存储：已加密" if self.cipher.enabled else "存储：未加密",
            style="Small.TLabel")
        self.security_label.pack(side=tk.LEFT, padx=(0, px(14)))
        self.save_button = ttk.Button(source_actions, text="保存助手稿", command=self._on_manual_save)
        self.save_button.pack(side=tk.LEFT)

        # ---------------- Word 协作（主界面常驻控制条） ----------------
        word_strip = tk.Frame(source, background=COLORS["field"], highlightthickness=0)
        word_strip.grid(row=3, column=0, columnspan=2, sticky="ew", pady=(px(8), 0))
        strip = tk.Frame(word_strip, background=COLORS["field"], padx=px(10), pady=px(8))
        strip.pack(fill=tk.X)
        strip.columnconfigure(5, weight=1)
        tk.Frame(strip, background=COLORS["primary"], width=px(4)).grid(
            row=0, column=0, rowspan=2, sticky="ns", padx=(0, px(10)))
        tk.Label(strip, text="Word 协作", background=COLORS["field"],
                 foreground=COLORS["text"], font=self.theme.bold).grid(
            row=0, column=1, sticky="w")
        self.word_scope_label = tk.Label(
            strip, text="仅 Microsoft Word", background=COLORS["field"],
            foreground=COLORS["muted"], font=self.theme.small)
        self.word_scope_label.grid(row=0, column=2, sticky="w", padx=(px(8), px(12)))
        self.word_sync_check = ttk.Checkbutton(
            strip, text="后台同步 Word", variable=self.word_sync_enabled_var,
            command=self._on_word_sync_toggle, style="Strip.TCheckbutton")
        self.word_sync_check.grid(row=0, column=3, sticky="w", padx=(0, px(12)))
        self.word_read_button = ttk.Button(
            strip, text="读取当前 Word", command=lambda: self._read_word_document())
        self.word_read_button.grid(row=0, column=4, sticky="w", padx=(0, px(8)))
        self.word_lock_button = ttk.Button(
            strip, text="重新锁定 Word", style="Accent.TButton",
            command=lambda: self._lock_current_word_document())
        self.word_lock_button.grid(row=0, column=5, sticky="w")
        self.word_f5_label = tk.Label(
            strip, text="F5", background=COLORS["field"],
            foreground=COLORS["muted"], font=self.theme.small)
        self.word_f5_label.grid(row=0, column=6, sticky="e", padx=(px(12), 0))
        word_status_row = tk.Frame(strip, background=COLORS["field"])
        word_status_row.grid(row=1, column=1, columnspan=6, sticky="ew", pady=(px(5), 0))
        word_status_row.columnconfigure(2, weight=1)
        self.word_status_dot = tk.Label(
            word_status_row, text="●", background=COLORS["field"],
            foreground=COLORS["muted"], font=self.theme.small)
        self.word_status_dot.grid(row=0, column=0, sticky="w")
        self.word_sync_status_var = tk.StringVar(value="未开启")
        self.word_sync_status_label = tk.Label(
            word_status_row, textvariable=self.word_sync_status_var,
            background=COLORS["field"], foreground=COLORS["muted"],
            font=self.theme.ui)
        self.word_sync_status_label.grid(row=0, column=1, sticky="w", padx=(px(4), px(16)))
        self.word_note_label = tk.Label(
            word_status_row, text="只同步正文，不修改 Word 文件",
            background=COLORS["field"], foreground=COLORS["muted"],
            font=self.theme.small)
        self.word_note_label.grid(row=0, column=2, sticky="w")

        # ---------------- 文件监视状态 ----------------
        source_states = ttk.Frame(source)
        source_states.grid(row=4, column=0, columnspan=2, sticky="ew", pady=(px(6), 0))
        source_states.columnconfigure(0, weight=1)
        self.docx_watch_status_var = tk.StringVar(value="文件监视：未启用")
        self.docx_watch_status_label = ttk.Label(source_states, textvariable=self.docx_watch_status_var,
                                                 style="Muted.TLabel", anchor="w")
        self.docx_watch_status_label.grid(row=0, column=0, sticky="ew")
        self.wps_backup_status_var = tk.StringVar(value="")
        self.wps_backup_status_label = ttk.Label(source_states, textvariable=self.wps_backup_status_var,
                                                 style="Warning.TLabel")
        self.wps_backup_status_label.grid(row=0, column=1, padx=(px(12), 0))

        # Pack the footer before the flexible workspace to protect it at small heights.
        footer = ttk.Frame(self.root, padding=(px(18), px(7)))
        footer.pack(side=tk.BOTTOM, fill=tk.X)
        footer.columnconfigure(0, weight=1)
        self.save_state_var = tk.StringVar(value="助手稿：尚未保存")
        self.save_state_label = ttk.Label(footer, textvariable=self.save_state_var, style="Muted.TLabel")
        self.save_state_label.grid(row=0, column=0, sticky="w")
        self.toolbar_interval_var = tk.StringVar()
        interval_box = ttk.Frame(footer)
        interval_box.grid(row=0, column=1, sticky="e", padx=(px(8), px(16)))
        ttk.Label(interval_box, text="自动保存", style="Small.TLabel").pack(side=tk.LEFT, padx=(0, px(6)))
        self.toolbar_interval_combo = ttk.Combobox(
            interval_box, textvariable=self.toolbar_interval_var, state="readonly", width=6)
        self.toolbar_interval_combo.pack(side=tk.LEFT)
        self.toolbar_interval_combo.bind("<<ComboboxSelected>>", self._on_autosave_interval_selected)
        self._refresh_toolbar_interval_control()
        ttk.Checkbutton(footer, text="剪贴板监听", variable=self.clipboard_enabled_var,
                        command=self._on_clipboard_toggle).grid(row=0, column=2, sticky="e")
        self.status_var = tk.StringVar(value="")
        self.status_label = ttk.Label(footer, textvariable=self.status_var, style="Info.TLabel",
                                      anchor="w", justify=tk.LEFT, wraplength=px(1100))
        self.status_label.grid(row=1, column=0, columnspan=3, sticky="ew", pady=(px(4), 0))
        ttk.Separator(self.root).pack(side=tk.BOTTOM, fill=tk.X)

        self.compact_nav = ttk.Frame(self.root, padding=(px(18), 0, px(18), px(8)))
        self.editor_page_button = ttk.Button(self.compact_nav, text="正文", command=lambda: self._show_workspace_page("editor"))
        self.editor_page_button.pack(side=tk.LEFT, padx=(0, px(8)))
        self.assistant_page_button = ttk.Button(self.compact_nav, text="AI / 版本", command=lambda: self._show_workspace_page("assistant"))
        self.assistant_page_button.pack(side=tk.LEFT)
        self.workspace = tk.PanedWindow(self.root, orient=tk.HORIZONTAL,
            background=COLORS["background"], borderwidth=0, sashwidth=px(12),
            sashrelief=tk.FLAT, opaqueresize=True)
        self.workspace.pack(fill=tk.BOTH, expand=True, padx=px(18), pady=(0, px(12)))
        self.editor_panel = ttk.Frame(self.workspace, style="Card.TFrame")
        self.assistant_panel = ttk.Frame(self.workspace, style="Card.TFrame")
        self.workspace.add(self.editor_panel, minsize=px(340), width=px(840), stretch="always")
        self.workspace.add(self.assistant_panel, minsize=px(350), width=px(440), stretch="always")
        self._build_editor(self.editor_panel)
        self._build_side_panel(self.assistant_panel)
        self.root.bind("<Configure>", self._on_workspace_resize, add="+")
        self._update_source_context()
        self._layout_after_id = self.root.after_idle(self._apply_workspace_layout)

    def _build_editor(self, parent: ttk.Frame) -> None:
        px = self.theme.px
        top = ttk.Frame(parent, padding=(px(16), px(12)))
        top.pack(fill=tk.X)
        top.columnconfigure(1, weight=1)
        ttk.Label(top, text="正文", style="Heading.TLabel").grid(row=0, column=0, sticky="w")
        self.section_var = tk.StringVar(value="当前章节：其他")
        self.section_label = ttk.Label(top, textvariable=self.section_var, style="Badge.TLabel")
        self.section_label.grid(row=0, column=1, sticky="w", padx=px(16))
        self.count_var = tk.StringVar(value="0 字 / 1 行")
        ttk.Label(top, textvariable=self.count_var, style="Muted.TLabel").grid(row=0, column=2, sticky="e")
        ttk.Separator(parent).pack(fill=tk.X)
        self.editor_details = ttk.Frame(parent, padding=(px(18), px(8)))
        self.section_overview_var = tk.StringVar(value="识别章节：暂无")
        self.section_overview_label = ttk.Label(self.editor_details,
            textvariable=self.section_overview_var, style="Small.TLabel", wraplength=px(600))
        self.section_overview_label.pack(fill=tk.X)
        bottom = ttk.Frame(parent, padding=(px(16), px(6)))
        bottom.pack(side=tk.BOTTOM, fill=tk.X)
        bottom.columnconfigure(0, weight=1)
        self.editor_hint_label = ttk.Label(bottom, text="纯文本编辑 · 不改变导出排版",
                                           style="Small.TLabel")
        self.editor_hint_label.grid(row=0, column=0, sticky="w")
        self.details_button = ttk.Button(bottom, text="章节信息", style="Quiet.TButton",
                                          command=self._toggle_editor_details)
        self.details_button.grid(row=0, column=1, sticky="e")
        editor_frame = ttk.Frame(parent)
        self.editor_frame = editor_frame
        editor_frame.pack(fill=tk.BOTH, expand=True)
        editor_frame.rowconfigure(0, weight=1)
        editor_frame.columnconfigure(0, weight=1)
        self.editor = tk.Text(editor_frame, width=1, height=1, wrap=tk.WORD,
            undo=True, maxundo=200, autoseparators=True, font=self.editor_font,
            spacing1=px(3), spacing2=px(7), spacing3=px(7),
            padx=px(24), pady=px(22), relief=tk.FLAT, borderwidth=0,
            highlightthickness=1, highlightbackground=COLORS["surface"],
            highlightcolor=COLORS["primary"], insertbackground=COLORS["text"],
            selectbackground=COLORS["selection"], selectforeground=COLORS["text"],
            inactiveselectbackground=COLORS["selection"], exportselection=False,
            background=COLORS["surface"], foreground=COLORS["text"])
        self.editor.grid(row=0, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(editor_frame, orient=tk.VERTICAL, command=self.editor.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.editor.configure(yscrollcommand=scrollbar.set)
        self.editor.tag_configure("section_heading", font=self.theme.heading,
            foreground=COLORS["text"], spacing1=px(16), spacing3=px(8))
        self.editor.tag_configure("search_hit", background="#fef08a")

    def _build_side_panel(self, parent: ttk.Frame) -> None:
        px = self.theme.px
        self.notebook = ttk.Notebook(parent)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=1, pady=1)
        self.ai_tab = ttk.Frame(self.notebook)
        self.version_tab = ttk.Frame(self.notebook, padding=px(14))
        self.notebook.add(self.ai_tab, text="AI 辅助")
        self.notebook.add(self.version_tab, text="版本历史")
        self._build_ai_tab()
        self._build_version_tab()
        # Eagerly construct settings variables so existing runtime callbacks remain valid.
        # Closing this nonmodal window withdraws it; it never destroys those widgets.
        self.settings_window = tk.Toplevel(self.root)
        self.settings_window.withdraw()
        self.settings_window.title("设置 · 论文实时写作助手")
        self.settings_window.transient(self.root)
        self.settings_window.protocol("WM_DELETE_WINDOW", self.settings_window.withdraw)
        self.settings_window.bind("<Escape>", lambda _event: self.settings_window.withdraw())
        self.settings_window.configure(background=COLORS["surface"])
        self.settings_window.minsize(px(620), min(px(480), self.root.winfo_screenheight()-px(100)))
        self.settings_tab = ttk.Frame(self.settings_window, padding=px(12))
        self.settings_tab.pack(fill=tk.BOTH, expand=True)
        self._build_settings_tab()

    def _build_ai_tab(self) -> None:
        """AI controls live in a scrollable column so high DPI never hides results."""
        px = self.theme.px
        outer = self.ai_tab
        outer.rowconfigure(0, weight=1)
        outer.columnconfigure(0, weight=1)
        self.ai_canvas = tk.Canvas(outer, highlightthickness=0, background=COLORS["surface"])
        self.ai_canvas.grid(row=0, column=0, sticky="nsew")
        self.ai_scrollbar = ttk.Scrollbar(outer, orient=tk.VERTICAL, command=self.ai_canvas.yview)
        self.ai_scrollbar.grid(row=0, column=1, sticky="ns")
        self.ai_canvas.configure(yscrollcommand=self.ai_scrollbar.set)
        parent = ttk.Frame(self.ai_canvas, padding=px(14))
        window_id = self.ai_canvas.create_window((0, 0), window=parent, anchor="nw")
        parent.bind("<Configure>", lambda _event: self.ai_canvas.configure(scrollregion=self.ai_canvas.bbox("all")))
        self.ai_canvas.bind("<Configure>", lambda event: self.ai_canvas.itemconfigure(window_id, width=event.width))

        def scroll_ai(event: tk.Event) -> str | None:
            bounds = self.ai_canvas.bbox("all")
            if bounds and bounds[3] > self.ai_canvas.winfo_height():
                self.ai_canvas.yview_scroll(-1 if event.delta > 0 else 1, "units")
                return "break"
            return None

        def bind_wheel(widget: tk.Misc) -> None:
            if widget.winfo_class() not in {"Text", "TCombobox", "TSpinbox", "Entry", "TEntry"}:
                widget.bind("<MouseWheel>", scroll_ai, add="+")
            for child in widget.winfo_children():
                bind_wheel(child)

        parent.columnconfigure(0, weight=1)
        ttk.Label(parent, text="处理设置", style="Small.TLabel").grid(row=0, column=0, sticky="w", pady=(0, px(8)))
        row = ttk.Frame(parent)
        row.grid(row=1, column=0, sticky="ew")
        row.columnconfigure(1, weight=1)
        ttk.Label(row, text="操作", style="Muted.TLabel").grid(row=0, column=0, padx=(0, px(12)))
        self.action_var = tk.StringVar(value=AI_ACTIONS[0])
        self.action_combo = ttk.Combobox(row, textvariable=self.action_var,
            values=list(AI_ACTIONS), state="readonly", width=14)
        self.action_combo.grid(row=0, column=1, sticky="ew")
        self.ai_scope_var = tk.StringVar(value="处理范围：全文（0 字）")
        ttk.Label(parent, textvariable=self.ai_scope_var, style="Badge.TLabel").grid(
            row=2, column=0, sticky="w", pady=(px(9), px(4)))
        ttk.Label(parent, text="未选中时处理全文；选中后只处理选区。",
                  style="Small.TLabel").grid(row=3, column=0, sticky="w", pady=(0, px(8)))
        extra = ttk.Frame(parent)
        extra.grid(row=4, column=0, sticky="ew")
        extra.columnconfigure(1, weight=1)
        ttk.Label(extra, text="补充要求", style="Muted.TLabel").grid(row=0, column=0, padx=(0, px(12)))
        self.extra_var = tk.StringVar()
        self.extra_entry = ttk.Entry(extra, textvariable=self.extra_var, width=10)
        self.extra_entry.grid(row=0, column=1, sticky="ew")
        run = ttk.Frame(parent)
        run.grid(row=5, column=0, sticky="ew", pady=(px(10), px(10)))
        run.columnconfigure(2, weight=1)
        self.ai_run_button = ttk.Button(run, text="生成结果", command=self._run_ai)
        self.ai_run_button.grid(row=0, column=0, sticky="w")
        self.ai_progress = ttk.Progressbar(run, mode="indeterminate", length=px(48))
        self.ai_progress.grid(row=0, column=1, padx=px(10))
        self.ai_status_var = tk.StringVar(value="Ctrl+Enter 生成")
        ttk.Label(run, textvariable=self.ai_status_var, style="Small.TLabel",
                  anchor="e").grid(row=0, column=2, sticky="e")
        ttk.Separator(parent).grid(row=6, column=0, sticky="ew")
        result_header = ttk.Frame(parent)
        result_header.grid(row=7, column=0, sticky="ew", pady=(px(10), px(6)))
        ttk.Label(result_header, text="建议结果", style="Subheading.TLabel").pack(side=tk.LEFT)
        ttk.Label(result_header, text="可编辑", style="Small.TLabel").pack(side=tk.LEFT, padx=px(10))
        ttk.Button(result_header, text="清空", style="Quiet.TButton",
                   command=self._clear_ai_output).pack(side=tk.RIGHT)
        output_frame = ttk.Frame(parent)
        output_frame.grid(row=8, column=0, sticky="ew")
        output_frame.columnconfigure(0, weight=1)
        self.ai_output = tk.Text(output_frame, width=1, height=8, wrap=tk.WORD,
            font=self.editor_font, padx=px(14), pady=px(12), spacing2=px(5),
            spacing3=px(5), relief=tk.FLAT, borderwidth=0, highlightthickness=1,
            highlightbackground=COLORS["border"], highlightcolor=COLORS["primary"],
            background=COLORS["field"], foreground=COLORS["text"],
            insertbackground=COLORS["text"], selectbackground=COLORS["selection"],
            selectforeground=COLORS["text"], exportselection=False)
        self.ai_output.grid(row=0, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(output_frame, orient=tk.VERTICAL, command=self.ai_output.yview)
        scroll.grid(row=0, column=1, sticky="ns")
        self.ai_output.configure(yscrollcommand=scroll.set)
        self.ai_empty_hint = tk.Label(self.ai_output,
            text="选中正文中的一段文字\n选择操作，再生成建议结果",
            font=self.theme.ui, foreground=COLORS["muted"], background=COLORS["field"],
            justify=tk.CENTER, wraplength=px(260))
        self.ai_empty_hint.place(relx=.5, rely=.45, anchor="center", relwidth=.88)
        self.ai_empty_hint.bind("<Button-1>", lambda _event: self.ai_output.focus_set())
        self.ai_output.bind("<<Modified>>", self._on_ai_output_modified)
        buttons = ttk.Frame(parent)
        buttons.grid(row=9, column=0, sticky="ew", pady=(px(10), 0))
        for col in range(3):
            buttons.columnconfigure(col, weight=1)
        self.ai_copy_button = ttk.Button(buttons, text="复制结果", style="Accent.TButton", command=self._copy_ai_result)
        self.ai_copy_button.grid(row=0, column=0, sticky="ew", padx=(0, px(6)))
        self.ai_insert_button = ttk.Button(buttons, text="插入助手稿", command=self._apply_ai_insert)
        self.ai_insert_button.grid(row=0, column=1, sticky="ew", padx=(0, px(6)))
        self.ai_replace_button = ttk.Button(buttons, text="替换选区", command=self._apply_ai_replace)
        self.ai_replace_button.grid(row=0, column=2, sticky="ew")
        self._set_ai_action_buttons(False)
        self.ai_privacy_label = ttk.Label(parent,
            text="生成时向模型服务发送选区或全文，请核对事实与引用。\n应用仅修改助手稿，不会自动回写 WPS。",
            style="Small.TLabel", justify=tk.LEFT, wraplength=px(360))
        self.ai_privacy_label.grid(row=10, column=0, sticky="ew", pady=(px(8), 0))
        bind_wheel(parent)
        parent.update_idletasks()
        self.ai_canvas.configure(scrollregion=self.ai_canvas.bbox("all"))

    def _on_ai_output_modified(self, _event: tk.Event | None = None) -> None:
        if not self.ai_output.edit_modified():
            return
        self.ai_output.edit_modified(False)
        if self.ai_output.get("1.0", "end-1c").strip():
            self.ai_empty_hint.place_forget()
        else:
            self.ai_empty_hint.place(relx=.5, rely=.45, anchor="center", relwidth=.88)

    def _open_settings(self) -> None:
        px = self.theme.px
        win = self.settings_window
        if not win.winfo_viewable():
            width = min(px(850), self.root.winfo_screenwidth()-px(60))
            height = min(px(820), self.root.winfo_screenheight()-px(100))
            x = max(0, min(self.root.winfo_x()+px(80), self.root.winfo_screenwidth()-width))
            y = max(0, min(self.root.winfo_y()+px(40), self.root.winfo_screenheight()-height))
            win.geometry(f"{width}x{height}+{x}+{y}")
        win.deiconify()
        win.lift()
        win.focus_set()

    def _show_source_details(self) -> None:
        path = self.config.doc_watch_path or "未选择"
        word = self.word_sync_status_var.get() or "Word 后台同步：关闭"
        messagebox.showinfo("来源详情",
            f"文件监视目标：\n{path}\n\n{word}\n\n"
            "WPS 文件监视只读取已保存的磁盘内容，不会自动回写源文件。",
            parent=self.root)

    def _toggle_editor_details(self) -> None:
        self._editor_details_open = not self._editor_details_open
        if self._editor_details_open:
            self.editor_details.pack(fill=tk.X, before=self.editor_frame)
        else:
            self.editor_details.pack_forget()
        self.details_button.configure(text="收起章节" if self._editor_details_open else "章节信息")

    def _update_source_context(self) -> None:
        if not hasattr(self, "source_name_var"):
            return
        if self._word_sync_is_locked():
            name = self._word_sync_document_name or "Word 文档"
            hint = "Microsoft Word 正文读取 · 文件监视暂不接管编辑区"
        elif self.config.doc_watch_enabled and self.config.doc_watch_path:
            name = Path(self.config.doc_watch_path).name
            hint = "保存后读取 · 不包含 WPS 未保存内容"
        else:
            name = self._document_name or "未选择来源文件"
            hint = "本地助手稿 · 可选择来源文件，或直接编辑正文"
        self.source_name_var.set(self._display_document_name(name, 44))
        self.source_hint_var.set(hint)

    def _on_workspace_resize(self, event: tk.Event) -> None:
        if event.widget is not self.root or self._closing:
            return
        if self._layout_after_id is not None:
            self.root.after_cancel(self._layout_after_id)
        self._layout_after_id = self.root.after(80, self._apply_workspace_layout)

    def _show_workspace_page(self, page: str) -> None:
        self._compact_page = page
        self._apply_workspace_layout()

    def _apply_workspace_layout(self) -> None:
        self._layout_after_id = None
        if self._closing or not self.root.winfo_exists():
            return
        px = self.theme.px
        width = self.root.winfo_width()
        compact = width < px(1120)
        changed = compact != self._compact_layout
        self._compact_layout = compact
        if compact:
            if not self.compact_nav.winfo_manager():
                self.compact_nav.pack(fill=tk.X, before=self.workspace)
            self.workspace.paneconfigure(self.editor_panel, hide=self._compact_page != "editor", minsize=px(240))
            self.workspace.paneconfigure(self.assistant_panel, hide=self._compact_page != "assistant", minsize=px(240))
            self.editor_page_button.configure(style="Accent.TButton" if self._compact_page == "editor" else "TButton")
            self.assistant_page_button.configure(style="Accent.TButton" if self._compact_page == "assistant" else "TButton")
            self.header_subtitle.pack_forget()
            self.security_label.pack_forget()
            for widget in (self.word_scope_label, self.word_note_label, self.word_f5_label):
                widget.grid_remove()
        else:
            self.compact_nav.pack_forget()
            self.workspace.paneconfigure(self.editor_panel, hide=False, minsize=px(340))
            self.workspace.paneconfigure(self.assistant_panel, hide=False, minsize=px(350))
            if not self.header_subtitle.winfo_manager():
                self.header_subtitle.pack(side=tk.LEFT, padx=(px(16), 0))
            if not self.security_label.winfo_manager():
                self.security_label.pack(side=tk.LEFT, padx=(0, px(14)), before=self.save_button)
            for widget in (self.word_scope_label, self.word_note_label, self.word_f5_label):
                if not widget.winfo_manager():
                    widget.grid()
            if changed:
                self.workspace.sash_place(0, int(max(1, self.workspace.winfo_width()) * .64), 0)
        self.status_label.configure(wraplength=max(px(240), width-px(42)))
        self.section_overview_label.configure(wraplength=max(px(200), self.editor_panel.winfo_width()-px(40)))
        self.ai_privacy_label.configure(wraplength=max(px(230), self.assistant_panel.winfo_width()-px(36)))
        self.source_name_label.configure(wraplength=max(px(180), width-px(590)))
        self.docx_watch_status_label.configure(wraplength=max(px(220), width-px(480)))
        # The settings form owns its width independently of the workspace split.

    def _build_version_tab(self) -> None:
        px = self.theme.px
        parent = self.version_tab
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(2, weight=1)
        parent.rowconfigure(4, weight=1)
        top = ttk.Frame(parent)
        top.grid(row=0, column=0, sticky="ew")
        ttk.Label(top, text="历史版本", style="Subheading.TLabel").pack(side=tk.LEFT)
        ttk.Button(top, text="刷新", style="Quiet.TButton", command=self._refresh_versions).pack(side=tk.RIGHT)
        ttk.Label(parent, text="最新在上 · “当前”标记当前版本", style="Small.TLabel").grid(
            row=1, column=0, sticky="w", pady=(0, px(8)))
        tree_frame = ttk.Frame(parent)
        tree_frame.grid(row=2, column=0, sticky="nsew")
        tree_frame.rowconfigure(0, weight=1)
        tree_frame.columnconfigure(0, weight=1)
        columns = ("state", "time", "source", "document", "chars", "note")
        self.version_tree = ttk.Treeview(tree_frame, columns=columns,
            displaycolumns=("state", "time", "source", "chars"), show="headings", selectmode="extended", height=4)
        for key, title, width in (("state", "状态", 52), ("time", "保存时间", 120), ("source", "来源", 90),
                                  ("document", "文档", 140), ("chars", "字数", 68), ("note", "说明", 160)):
            self.version_tree.heading(key, text=title)
            self.version_tree.column(key, width=px(width), minwidth=px(40),
                                     anchor=tk.CENTER if key == "state" else (tk.E if key == "chars" else tk.W),
                                     stretch=key in {"time", "source"})
        self.version_tree.grid(row=0, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.version_tree.yview)
        scroll.grid(row=0, column=1, sticky="ns")
        self.version_tree.configure(yscrollcommand=scroll.set)
        self.version_tree.bind("<Control-a>", self._select_all_versions_event)
        self.version_tree.bind("<Button-3>", self._show_version_menu)
        self.version_menu = tk.Menu(self.root, tearoff=False)
        self.version_compare_submenu = tk.Menu(self.version_menu, tearoff=False)
        self.version_compare_submenu.add_command(label="与当前助手稿对比", command=self._compare_selected_version)
        self.version_menu.add_cascade(label="对比", menu=self.version_compare_submenu)
        self.version_menu.add_command(label="恢复所选版本", command=self._rollback_selected)
        self.version_menu.add_separator()
        self.version_menu.add_command(label="删除所选版本…", command=self._delete_selected_versions)
        self.version_preview_title_var = tk.StringVar(value="版本详情")
        ttk.Label(parent, textvariable=self.version_preview_title_var, style="Small.TLabel",
                  wraplength=px(360), justify=tk.LEFT).grid(row=3, column=0, sticky="ew", pady=px(8))
        preview = ttk.Frame(parent)
        preview.grid(row=4, column=0, sticky="nsew")
        preview.rowconfigure(0, weight=1)
        preview.columnconfigure(0, weight=1)
        self.version_preview = tk.Text(preview, width=1, height=3, wrap=tk.WORD,
            font=self.editor_font, padx=px(12), pady=px(10), spacing2=px(5),
            relief=tk.FLAT, borderwidth=0, highlightthickness=1,
            highlightbackground=COLORS["border"], background=COLORS["field"],
            foreground=COLORS["text"], selectbackground=COLORS["selection"],
            selectforeground=COLORS["text"], exportselection=False, state=tk.DISABLED)
        self.version_preview.grid(row=0, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(preview, orient=tk.VERTICAL, command=self.version_preview.yview)
        scroll.grid(row=0, column=1, sticky="ns")
        self.version_preview.configure(yscrollcommand=scroll.set)
        buttons = ttk.Frame(parent)
        buttons.grid(row=5, column=0, sticky="ew", pady=(px(10), 0))
        self.version_compare_button = ttk.Button(buttons, text="对比当前稿", command=self._compare_selected_version)
        self.version_compare_button.pack(side=tk.LEFT, padx=(0, px(6)))
        self.rollback_button = ttk.Button(buttons, text="恢复所选", command=self._rollback_selected)
        self.rollback_button.pack(side=tk.LEFT)
        tools = ttk.Menubutton(buttons, text="更多")
        tools.pack(side=tk.RIGHT)
        menu = tk.Menu(tools, tearoff=False)
        menu.add_command(label="恢复上一版本", command=self._rollback_previous)
        menu.add_command(label="打开版本目录", command=self._open_versions_dir)
        tools.configure(menu=menu)
        delete = ttk.Frame(parent)
        delete.grid(row=6, column=0, sticky="ew", pady=(px(6), 0))
        self.version_select_all_button = ttk.Button(delete, text="全选", style="Quiet.TButton", command=self._select_all_versions)
        self.version_select_all_button.pack(side=tk.LEFT)
        self.version_delete_button = ttk.Button(delete, text="删除所选…", style="Danger.TButton", command=self._delete_selected_versions)
        self.version_delete_button.pack(side=tk.LEFT, padx=px(4))
        self.version_clear_all_button = ttk.Button(delete, text="清空历史…", style="Danger.TButton", command=self._clear_all_versions)
        self.version_clear_all_button.pack(side=tk.RIGHT)
        ttk.Label(parent, text="恢复前保留当前稿；删除历史不可撤销。",
                  style="Small.TLabel").grid(row=7, column=0, sticky="w", pady=(px(8), 0))

    def _build_settings_tab(self) -> None:
        """带纵向滚动的设置页。"""
        container = self.settings_tab
        container.rowconfigure(0, weight=1)
        container.columnconfigure(0, weight=1)

        canvas = tk.Canvas(container, highlightthickness=0, background=COLORS["surface"])
        scrollbar = ttk.Scrollbar(container, orient=tk.VERTICAL, command=canvas.yview)
        canvas.grid(row=0, column=0, sticky="nsew")
        scrollbar.grid(row=0, column=1, sticky="ns")
        canvas.configure(yscrollcommand=scrollbar.set)

        inner = ttk.Frame(canvas, padding=8)
        window_id = canvas.create_window((0, 0), window=inner, anchor="nw")
        inner.bind(
            "<Configure>",
            lambda _event: canvas.configure(scrollregion=canvas.bbox("all")),
        )
        def fit_settings(event: tk.Event) -> None:
            canvas.itemconfigure(window_id, width=event.width)
            for group in inner.winfo_children():
                for widget in group.winfo_children():
                    if isinstance(widget, ttk.Label) and int(widget.cget("wraplength") or 0):
                        span = int(widget.grid_info().get("columnspan", 1))
                        inset = 64 if span > 1 or widget.winfo_manager() == "pack" else 180
                        widget.configure(wraplength=max(self.theme.px(220), event.width-self.theme.px(inset)))

        canvas.bind("<Configure>", fit_settings)

        def scroll_settings(event: tk.Event) -> str | None:
            if event.widget.winfo_class() in {"TCombobox", "TSpinbox"}:
                return None
            bounds = canvas.bbox("all")
            if bounds and bounds[3] > canvas.winfo_height():
                canvas.yview_scroll(-1 if event.delta > 0 else 1, "units")
                return "break"
            return None

        self.settings_window.bind("<MouseWheel>", scroll_settings, add="+")

        # -------------------- AI 设置 --------------------
        ai_frame = ttk.LabelFrame(inner, text="AI 接口", padding=10)
        ai_frame.pack(fill=tk.X, pady=(0, 10))
        ai_frame.columnconfigure(0, minsize=92)
        ai_frame.columnconfigure(1, weight=1)

        self.set_provider_var = tk.StringVar(value=self.config.provider)
        ttk.Label(ai_frame, text="接口类型").grid(
            row=0, column=0, sticky="w", pady=4
        )
        ttk.Combobox(
            ai_frame,
            textvariable=self.set_provider_var,
            values=["anthropic", "openai_compatible"],
            state="readonly",
        ).grid(row=0, column=1, sticky="ew", pady=4)
        ttk.Label(
            ai_frame,
            text=(
                "anthropic = Claude 官方 SDK\n"
                "openai_compatible = DeepSeek / OpenAI 等兼容接口"
            ),
            style="Muted.TLabel",
            wraplength=450,
            justify=tk.LEFT,
        ).grid(row=1, column=1, sticky="w", pady=(0, 4))

        self.set_api_key_var = tk.StringVar(value=self.config.api_key)
        ttk.Label(ai_frame, text="API Key").grid(
            row=2, column=0, sticky="w", pady=4
        )
        ttk.Entry(
            ai_frame, textvariable=self.set_api_key_var, show="*"
        ).grid(row=2, column=1, sticky="ew", pady=4)
        ttk.Label(
            ai_frame,
            text=(
                "会明文写入本机 config.ini。也可使用环境变量\n"
                "ANTHROPIC_API_KEY 或 PAPER_ASSISTANT_API_KEY。"
            ),
            style="Muted.TLabel",
            wraplength=450,
            justify=tk.LEFT,
        ).grid(row=3, column=1, sticky="w", pady=(0, 4))

        self.set_base_url_var = tk.StringVar(value=self.config.base_url)
        ttk.Label(ai_frame, text="服务地址").grid(
            row=4, column=0, sticky="w", pady=4
        )
        ttk.Entry(ai_frame, textvariable=self.set_base_url_var).grid(
            row=4, column=1, sticky="ew", pady=4
        )
        ttk.Label(
            ai_frame,
            text=(
                "Anthropic 通常留空；DeepSeek 示例：\n"
                "https://api.deepseek.com/v1"
            ),
            style="Muted.TLabel",
            wraplength=450,
            justify=tk.LEFT,
        ).grid(row=5, column=1, sticky="w", pady=(0, 4))

        self.set_model_var = tk.StringVar(value=self.config.model)
        ttk.Label(ai_frame, text="模型").grid(
            row=6, column=0, sticky="w", pady=4
        )
        ttk.Entry(ai_frame, textvariable=self.set_model_var).grid(
            row=6, column=1, sticky="ew", pady=4
        )
        ttk.Label(
            ai_frame,
            text=(
                "Claude 默认 claude-opus-5-5；\n"
                "DeepSeek 可填 deepseek-chat。"
            ),
            style="Muted.TLabel",
            wraplength=450,
            justify=tk.LEFT,
        ).grid(row=7, column=1, sticky="w", pady=(0, 4))

        params = ttk.Frame(ai_frame)
        params.grid(row=8, column=1, sticky="ew", pady=4)
        ttk.Label(ai_frame, text="生成参数").grid(
            row=8, column=0, sticky="w", pady=4
        )
        ttk.Label(params, text="生成随机性").grid(row=0, column=0, sticky="w", pady=3)
        self.set_temperature_var = tk.StringVar(
            value=f"{self.config.temperature:g}"
        )
        ttk.Spinbox(
            params,
            from_=0.0,
            to=2.0,
            increment=0.1,
            width=5,
            textvariable=self.set_temperature_var,
        ).grid(row=0, column=1, sticky="w", padx=(8, 0), pady=3)
        ttk.Label(params, text="最大输出 Token").grid(row=1, column=0, sticky="w", pady=3)
        self.set_max_tokens_var = tk.StringVar(value=str(self.config.max_tokens))
        ttk.Spinbox(
            params,
            from_=256,
            to=128000,
            increment=256,
            width=7,
            textvariable=self.set_max_tokens_var,
        ).grid(row=1, column=1, sticky="w", padx=(8, 0), pady=3)
        ttk.Label(params, text="请求超时（秒）").grid(row=2, column=0, sticky="w", pady=3)
        self.set_timeout_var = tk.StringVar(value=str(self.config.timeout))
        ttk.Spinbox(
            params,
            from_=10,
            to=600,
            increment=10,
            width=5,
            textvariable=self.set_timeout_var,
        ).grid(row=2, column=1, sticky="w", padx=(8, 0), pady=3)
        ttk.Label(
            ai_frame,
            text=(
                "temperature 仅对 OpenAI 兼容接口生效；\n"
                "Claude 新模型不接受该参数。"
            ),
            style="Muted.TLabel",
            wraplength=450,
            justify=tk.LEFT,
        ).grid(row=9, column=1, sticky="w", pady=(0, 4))

        # -------------------- 保存设置 --------------------
        save_frame = ttk.LabelFrame(inner, text="保存与版本", padding=10)
        save_frame.pack(fill=tk.X, pady=(0, 10))
        save_frame.columnconfigure(1, weight=1)

        ttk.Label(save_frame, text="数据目录").grid(
            row=0, column=0, sticky="w", pady=4
        )
        self.set_data_dir_var = tk.StringVar(
            value=str(self.config.resolved_data_dir)
        )
        dir_row = ttk.Frame(save_frame)
        dir_row.grid(row=0, column=1, sticky="ew", pady=4)
        dir_row.columnconfigure(0, weight=1)
        ttk.Entry(dir_row, textvariable=self.set_data_dir_var).grid(
            row=0, column=0, sticky="ew"
        )
        ttk.Button(dir_row, text="浏览…", command=self._browse_data_dir).grid(
            row=0, column=1, padx=(6, 0)
        )
        ttk.Label(
            save_frame,
            text="可在保存时选择复制旧数据并立即切换；不复制则重启后生效。",
            style="Warning.TLabel",
            wraplength=450,
            justify=tk.LEFT,
        ).grid(row=1, column=1, sticky="w", pady=(0, 4))

        ttk.Label(save_frame, text="自动保存间隔").grid(
            row=2, column=0, sticky="w", pady=4
        )
        interval_row = ttk.Frame(save_frame)
        interval_row.grid(row=2, column=1, sticky="w", pady=4)
        self.set_interval_var = tk.StringVar(
            value=str(self.config.autosave_interval)
        )
        ttk.Spinbox(
            interval_row,
            from_=5,
            to=3600,
            increment=5,
            width=8,
            textvariable=self.set_interval_var,
        ).pack(side=tk.LEFT)
        ttk.Label(interval_row, text="秒").pack(side=tk.LEFT, padx=(5, 8))
        for seconds in (5, 10):
            ttk.Button(
                interval_row,
                text=f"{seconds} 秒",
                width=4,
                command=lambda value=seconds: self.set_interval_var.set(
                    str(value)
                ),
            ).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Label(interval_row, text="最大版本数").pack(
            side=tk.LEFT, padx=(6, 0)
        )
        self.set_max_versions_var = tk.StringVar(
            value=str(self.config.max_versions)
        )
        ttk.Spinbox(
            interval_row,
            from_=10,
            to=10000,
            increment=10,
            width=8,
            textvariable=self.set_max_versions_var,
        ).pack(side=tk.LEFT, padx=(5, 0))

        formats = ttk.Frame(save_frame)
        formats.grid(row=3, column=1, sticky="w", pady=4)
        self.set_txt_var = tk.BooleanVar(value=self.config.save_txt)
        self.set_docx_var = tk.BooleanVar(value=self.config.save_docx)
        self.set_json_var = tk.BooleanVar(value=self.config.save_json)
        ttk.Checkbutton(formats, text="TXT", variable=self.set_txt_var).pack(
            side=tk.LEFT, padx=(0, 12)
        )
        ttk.Checkbutton(formats, text="DOCX", variable=self.set_docx_var).pack(
            side=tk.LEFT, padx=(0, 12)
        )
        ttk.Checkbutton(formats, text="JSON", variable=self.set_json_var).pack(
            side=tk.LEFT
        )
        ttk.Label(save_frame, text="保存格式").grid(
            row=3, column=0, sticky="w", pady=4
        )

        # -------------------- 剪贴板设置 --------------------
        clip_frame = ttk.LabelFrame(inner, text="剪贴板协同", padding=10)
        clip_frame.pack(fill=tk.X, pady=(0, 10))
        clip_frame.columnconfigure(1, weight=1)

        self.set_clipboard_enabled_var = tk.BooleanVar(
            value=self.config.clipboard_enabled
        )
        ttk.Checkbutton(
            clip_frame,
            text="启动时监听剪贴板",
            variable=self.set_clipboard_enabled_var,
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=4)

        ttk.Label(clip_frame, text="导入模式").grid(
            row=1, column=0, sticky="w", pady=4
        )
        self.set_clipboard_mode_var = tk.StringVar(
            value=self.config.clipboard_mode
        )
        ttk.Combobox(
            clip_frame,
            textvariable=self.set_clipboard_mode_var,
            values=["auto", "append", "replace", "ask"],
            state="readonly",
            width=12,
        ).grid(row=1, column=1, sticky="w", pady=4)
        ttk.Label(
            clip_frame,
            text=(
                "auto=智能判断（全文替换/片段追加）；append=总是追加；"
                "replace=总是替换全文；ask=每次询问。"
            ),
            style="Muted.TLabel",
            wraplength=470,
            justify=tk.LEFT,
        ).grid(row=2, column=0, columnspan=2, sticky="w", pady=(0, 4))

        # -------------------- Word 后台同步 --------------------
        word_frame = ttk.LabelFrame(inner, text="Word 后台同步", padding=10)
        word_frame.pack(fill=tk.X, pady=(0, 10))
        word_frame.columnconfigure(1, weight=1)

        self.set_word_sync_enabled_var = tk.BooleanVar(
            value=self.config.word_sync_enabled
        )
        ttk.Checkbutton(
            word_frame,
            text="启用后台实时同步（始终镜像 Word 到编辑区）",
            variable=self.set_word_sync_enabled_var,
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=4)

        ttk.Label(word_frame, text="轮询间隔").grid(
            row=1, column=0, sticky="w", pady=4
        )
        interval_word_row = ttk.Frame(word_frame)
        interval_word_row.grid(row=1, column=1, sticky="w", pady=4)
        self.set_word_sync_interval_var = tk.StringVar(
            value=str(max(1, round(self.config.word_sync_poll_ms / 1000)))
        )
        ttk.Spinbox(
            interval_word_row,
            from_=1,
            to=10,
            increment=1,
            width=6,
            textvariable=self.set_word_sync_interval_var,
        ).pack(side=tk.LEFT)
        ttk.Label(interval_word_row, text="秒").pack(side=tk.LEFT, padx=(4, 0))

        self.word_sync_detail_var = tk.StringVar(value="Word：关闭")
        ttk.Label(
            word_frame,
            textvariable=self.word_sync_detail_var,
            style="Muted.TLabel",
            wraplength=450,
            justify=tk.LEFT,
        ).grid(row=2, column=0, columnspan=2, sticky="w", pady=(4, 2))

        word_buttons = ttk.Frame(word_frame)
        word_buttons.grid(row=3, column=0, columnspan=2, sticky="w", pady=4)
        self.word_button = ttk.Button(
            word_buttons, text="读取 / 重新锁定 Word", command=self._on_word_toolbar_action
        )
        self.word_button.pack(side=tk.LEFT, padx=(0, 6))
        self.word_relock_button = ttk.Button(
            word_buttons,
            text="锁定当前 Word 文档",
            command=self._lock_current_word_document,
        )
        self.word_relock_button.pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            word_buttons,
            text="载入最近 Word 快照",
            command=self._load_word_sync_recovery,
        ).pack(side=tk.LEFT)

        self.word_recovery_info_var = tk.StringVar(value="最近 Word 快照：暂无")
        ttk.Label(
            word_frame,
            textvariable=self.word_recovery_info_var,
            style="Muted.TLabel",
            wraplength=450,
            justify=tk.LEFT,
        ).grid(row=4, column=0, columnspan=2, sticky="w", pady=(2, 2))

        ttk.Label(
            word_frame,
            text=(
                "范围：仅同步 Word 正文，不含页眉、页脚、\n"
                "批注、脚注、图片和公式。\n"
                "覆盖：Word 变化会替换编辑区；覆盖前为未保存的\n"
                "本地/AI 改动生成版本。\n"
                "锁定：首次识别的文档；切换请点“重新锁定”。\n"
                "运行：最小化后继续；关闭程序后停止。"
            ),
            style="Warning.TLabel",
            wraplength=450,
            justify=tk.LEFT,
        ).grid(row=5, column=0, columnspan=2, sticky="w", pady=(4, 0))

        # -------------------- 文件监视（WPS/任意 docx） --------------------
        doc_watch_frame = ttk.LabelFrame(
            inner, text="文件监视（WPS/任意 docx）", padding=10
        )
        doc_watch_frame.pack(fill=tk.X, pady=(0, 10))
        doc_watch_frame.columnconfigure(1, weight=1)

        self.set_docx_watch_enabled_var = tk.BooleanVar(
            value=self.config.doc_watch_enabled
        )
        ttk.Checkbutton(
            doc_watch_frame,
            text="启用文件监视（只读 .docx 的磁盘变化，不调用 COM）",
            variable=self.set_docx_watch_enabled_var,
            command=self._on_docx_watch_toggle,
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=4)

        ttk.Label(doc_watch_frame, text="文件路径").grid(
            row=1, column=0, sticky="w", pady=4
        )
        path_row = ttk.Frame(doc_watch_frame)
        path_row.grid(row=1, column=1, sticky="ew", pady=4)
        path_row.columnconfigure(0, weight=1)
        self.set_docx_watch_path_var = tk.StringVar(
            value=self.config.doc_watch_path
        )
        ttk.Entry(
            path_row, textvariable=self.set_docx_watch_path_var
        ).grid(row=0, column=0, sticky="ew")
        ttk.Button(
            path_row, text="浏览…", command=self._browse_docx_watch_path
        ).grid(row=0, column=1, padx=(6, 0))

        ttk.Label(doc_watch_frame, text="轮询间隔").grid(
            row=2, column=0, sticky="w", pady=4
        )
        doc_interval_row = ttk.Frame(doc_watch_frame)
        doc_interval_row.grid(row=2, column=1, sticky="w", pady=4)
        self.set_docx_watch_interval_var = tk.StringVar(
            value=str(self.config.doc_watch_interval_ms)
        )
        ttk.Spinbox(
            doc_interval_row,
            from_=500,
            to=10000,
            increment=500,
            width=7,
            textvariable=self.set_docx_watch_interval_var,
        ).pack(side=tk.LEFT)
        ttk.Label(doc_interval_row, text="毫秒").pack(
            side=tk.LEFT, padx=(4, 12)
        )
        ttk.Label(doc_interval_row, text="超时提醒").pack(side=tk.LEFT)
        self.set_docx_watch_stale_var = tk.StringVar(
            value=str(self.config.doc_watch_stale_warn_minutes)
        )
        ttk.Spinbox(
            doc_interval_row,
            from_=1,
            to=1440,
            increment=1,
            width=6,
            textvariable=self.set_docx_watch_stale_var,
        ).pack(side=tk.LEFT, padx=(4, 0))
        ttk.Label(doc_interval_row, text="分钟").pack(
            side=tk.LEFT, padx=(4, 0)
        )

        self.docx_watch_detail_var = tk.StringVar(value="文件：未监视")
        ttk.Label(
            doc_watch_frame,
            textvariable=self.docx_watch_detail_var,
            style="Muted.TLabel",
            wraplength=450,
            justify=tk.LEFT,
        ).grid(row=3, column=0, columnspan=2, sticky="w", pady=(4, 2))

        doc_buttons = ttk.Frame(doc_watch_frame)
        doc_buttons.grid(row=4, column=0, columnspan=2, sticky="w", pady=4)
        ttk.Button(
            doc_buttons,
            text="选择监视文件…",
            command=self._choose_docx_watch_file,
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            doc_buttons,
            text="载入最近文件快照",
            command=self._load_docx_watch_recovery,
        ).pack(side=tk.LEFT)

        self.docx_watch_recovery_info_var = tk.StringVar(
            value="最近文件快照：暂无"
        )
        ttk.Label(
            doc_watch_frame,
            textvariable=self.docx_watch_recovery_info_var,
            style="Muted.TLabel",
            wraplength=450,
            justify=tk.LEFT,
        ).grid(row=5, column=0, columnspan=2, sticky="w", pady=(2, 2))

        ttk.Label(
            doc_watch_frame,
            text=(
                "WPS 用户请从顶部“选择来源”选择文件或尝试识别文档；修改后按 Ctrl+S。\n"
                "原理：只轮询磁盘上的 .docx/.wps 的修改时间和大小，变化后只读解析；\n"
                "文件未保存时磁盘不变，所以同步延迟约等于保存间隔 + 轮询间隔。\n"
                "不会调用 COM、不会启动/修改 WPS 或 Word。\n"
                "不能监视数据目录内的文件；~$ 临时文件会被忽略。"
            ),
            style="Warning.TLabel",
            wraplength=450,
            justify=tk.LEFT,
        ).grid(row=6, column=0, columnspan=2, sticky="w", pady=(4, 0))

        ttk.Separator(doc_watch_frame, orient=tk.HORIZONTAL).grid(
            row=7, column=0, columnspan=2, sticky="ew", pady=(8, 6)
        )
        self.set_wps_backup_enabled_var = tk.BooleanVar(
            value=self.config.wps_backup_enabled
        )
        ttk.Checkbutton(
            doc_watch_frame,
            text="读取 WPS 备份快照（实验）",
            variable=self.set_wps_backup_enabled_var,
            command=self._on_wps_backup_toggle,
        ).grid(row=8, column=0, columnspan=2, sticky="w", pady=2)
        ttk.Label(
            doc_watch_frame,
            text="依赖 WPS 定时备份，间隔不固定，可能不可用；只读，失败静默。",
            style="Muted.TLabel",
            wraplength=450,
            justify=tk.LEFT,
        ).grid(row=9, column=0, columnspan=2, sticky="w", pady=(0, 4))
        self.wps_backup_detail_var = tk.StringVar(value="WPS 备份：未启用")
        ttk.Label(
            doc_watch_frame,
            textvariable=self.wps_backup_detail_var,
            style="Muted.TLabel",
            wraplength=450,
            justify=tk.LEFT,
        ).grid(row=10, column=0, columnspan=2, sticky="w", pady=(0, 2))

        ttk.Separator(doc_watch_frame, orient=tk.HORIZONTAL).grid(
            row=11, column=0, columnspan=2, sticky="ew", pady=(8, 6)
        )
        self.set_wps_native_enabled_var = tk.BooleanVar(
            value=self.config.wps_native_enabled
        )
        ttk.Checkbutton(
            doc_watch_frame,
            text="允许监视 .wps 原生文件（实验）",
            variable=self.set_wps_native_enabled_var,
            command=self._on_wps_native_toggle,
        ).grid(row=12, column=0, columnspan=2, sticky="w", pady=2)
        ttk.Label(
            doc_watch_frame,
            text="格式不保证；若读取失败，请在 WPS 中另存为 .docx。",
            style="Muted.TLabel",
            wraplength=450,
            justify=tk.LEFT,
        ).grid(row=13, column=0, columnspan=2, sticky="w", pady=(0, 2))

        # -------------------- 安全状态 --------------------
        security_frame = ttk.LabelFrame(inner, text="安全与隐私", padding=10)
        security_frame.pack(fill=tk.X, pady=(0, 10))
        self.set_security_label_var = tk.StringVar(
            value=encryption_status_text(self.config)
        )
        ttk.Label(
            security_frame,
            textvariable=self.set_security_label_var,
            style="Muted.TLabel",
            wraplength=470,
            justify=tk.LEFT,
        ).pack(anchor="w")
        ttk.Label(
            security_frame,
            text=(
                "论文数据只保存在本机。\n"
                "执行 AI 功能时，选区或全文会发送给所配置的模型服务；"
                "不发送其他本地信息。"
            ),
            style="Muted.TLabel",
            wraplength=470,
            justify=tk.LEFT,
        ).pack(anchor="w", pady=(5, 0))

        button_row = ttk.Frame(container, padding=(8, 10))
        button_row.grid(row=1, column=0, columnspan=2, sticky="ew")
        ttk.Button(
            button_row,
            text="保存设置",
            style="Accent.TButton",
            command=self._save_settings,
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            button_row, text="打开配置文件", command=self._open_config_file
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            button_row, text="打开当前数据目录", command=self._open_data_dir
        ).pack(side=tk.LEFT)

        ttk.Label(
            inner,
            text=(
                "加密开关、剪贴板轮询间隔等高级项请在 config.ini 中修改，"
                "重启后生效。修改加密配置前请先导出需要保留的明文副本。"
            ),
            style="Warning.TLabel",
            wraplength=480,
            justify=tk.LEFT,
        ).pack(fill=tk.X, pady=(0, 8))

    # ==================================================================
    # 事件绑定与启动
    # ==================================================================
    def _bind_events(self) -> None:
        self.editor.bind("<<Modified>>", self._on_editor_modified)
        self.editor.bind("<<Selection>>", lambda _event: self._update_ai_scope())
        self.editor.bind(
            "<KeyRelease>", lambda _event: self._schedule_section_refresh()
        )
        self.editor.bind(
            "<ButtonRelease-1>", lambda _event: self._schedule_section_refresh()
        )
        self.extra_entry.bind("<Return>", lambda _event: self._run_ai())
        self.version_tree.bind("<<TreeviewSelect>>", self._on_version_select)
        self.root.bind("<Control-s>", self._on_ctrl_s)
        self.root.bind("<Control-Return>", self._on_ctrl_enter)
        self.root.bind("<F5>", lambda _event: self._lock_current_word_document())
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

    def _load_initial_document(self) -> None:
        """恢复当前稿；如果 current 文件缺失但存在版本，则恢复最新版本。"""
        loaded = LoadedDocument()
        try:
            loaded = self.storage.load_current()
        except StorageError as exc:
            # 本地有文件但无法读取，最常见原因是加密口令/开关与旧数据不一致。
            # 此时绝不能以空稿继续运行，否则下一次保存可能覆盖旧数据。
            # 交给 main 弹出可读错误并退出，保证“只提示、不覆盖”。
            self.logger.error("启动读取当前稿失败，已停止启动：%s", exc)
            raise

        if loaded.found:
            self.last_saved_text = loaded.text
            self.current_version_id = str(
                loaded.metadata.get("current_version_id") or ""
            )
            self._document_name = self._clean_document_name(
                loaded.metadata.get("document_name")
            )
            self._set_editor_text(loaded.text)
            self.editor.edit_reset()
            self.last_saved_at = now_display()
            self.dirty = False
            if loaded.source_path is not None:
                self.logger.info(
                    "已恢复当前稿：%s（%d 字符）",
                    loaded.source_path.name,
                    len(loaded.text),
                )
            self._startup_notices.extend(loaded.warnings)
            self._set_status(
                f"已恢复上次文稿（{format_size(len(loaded.text))}）。", "success"
            )
        else:
            latest = self.versions.latest()
            word_recovery: dict[str, object] | None = None
            try:
                word_recovery = self.storage.load_word_sync_recovery()
            except (StorageError, CipherError) as exc:
                self.logger.warning("启动时读取 Word 快照失败：%s", exc)

            file_recovery: dict[str, object] | None = None
            try:
                file_recovery = self.storage.load_file_watch_recovery()
            except (StorageError, CipherError) as exc:
                self.logger.warning("启动时读取文件监视快照失败：%s", exc)

            use_word_recovery = False
            if word_recovery and isinstance(word_recovery.get("text"), str):
                if latest is None:
                    use_word_recovery = True
                else:
                    try:
                        use_word_recovery = float(
                            word_recovery.get("timestamp") or 0
                        ) > float(latest.timestamp)
                    except (TypeError, ValueError):
                        use_word_recovery = False

            if use_word_recovery and word_recovery is not None:
                recovery_text = str(word_recovery.get("text") or "")
                self.current_version_id = ""
                self.last_saved_text = ""
                self._set_editor_text(recovery_text)
                self.editor.edit_reset()
                self.dirty = True
                self._word_sync_recovery_meta = word_recovery
                self._document_name = self._clean_document_name(
                    word_recovery.get("document_name")
                )
                doc_name = self._document_name or "Word 文档"
                self._startup_notices.append(
                    f"未找到 current 文稿，已恢复最近的 Word 后台快照"
                    f"（{doc_name}）。程序会自动保存它。"
                )
                self.logger.warning(
                    "current 缺失，已恢复 Word 后台快照：%s", doc_name
                )
            elif (
                not use_word_recovery
                and latest is None
                and file_recovery is not None
                and isinstance(file_recovery.get("text"), str)
            ):
                # 文件监视快照是低优先级兜底：只在没有 current、没有历史版本、
                # 也没有 Word 后台快照时使用。
                recovery_text = str(file_recovery.get("text") or "")
                self.current_version_id = ""
                self.last_saved_text = ""
                self._set_editor_text(recovery_text)
                self.editor.edit_reset()
                self.dirty = True
                self._docx_watch_recovery_meta = file_recovery
                self._document_name = self._clean_document_name(
                    file_recovery.get("document_name")
                )
                doc_name = self._document_name or "文件"
                self._startup_notices.append(
                    f"未找到 current 文稿，已恢复最近的文件监视快照"
                    f"（{doc_name}）。程序会自动保存它。"
                )
                self.logger.warning(
                    "current 缺失，已恢复文件监视快照：%s", doc_name
                )
            elif latest is not None:
                try:
                    snapshot = self.versions.get_version(latest.version_id)
                    self.current_version_id = latest.version_id
                    self._document_name = self._clean_document_name(
                        latest.document_name
                    )
                    self.last_saved_text = ""
                    self._set_editor_text(snapshot.text)
                    self.editor.edit_reset()
                    self.dirty = True
                    self._startup_notices.append(
                        "未找到 current 文稿，已把最新历史版本恢复到编辑区。"
                        "程序会自动保存它。"
                    )
                    self.logger.warning("current 缺失，已恢复最新版本 %s", latest.version_id)
                except VersionError as exc:
                    self._startup_notices.append(f"恢复最新版本失败：{exc}")
                    self.logger.error("恢复最新版本失败：%s", exc)
            else:
                self._set_editor_text("")
                self.dirty = False
                self._set_status("新建空白文稿。可从 Word 复制内容开始写作。", "info")
            self.last_saved_at = ""

        self._refresh_sections()
        self._update_counts()
        self._update_save_state()
        self._update_ai_scope()
        # 历史 current.json 可能记录了已被删除的版本号。启动时校验并重新
        # 按内容哈希匹配，避免版本树显示不存在的“当前版本”。
        self._reconcile_current_version_id()
        # 旧 current.json 没有 document_name 时，尽量从当前版本记录中补回。
        if not self._document_name and self.current_version_id:
            try:
                current_snapshot = self.versions.get_version(
                    self.current_version_id
                )
            except VersionError:
                current_snapshot = None
            if current_snapshot is not None:
                self._document_name = self._clean_document_name(
                    current_snapshot.record.document_name
                )

    def _start_clipboard_monitor(self) -> None:
        self.clipboard_monitor = ClipboardMonitor(
            self.root,
            self._on_clipboard_text,
            interval_ms=self.config.clipboard_poll_ms,
            min_chars=self.config.clipboard_min_chars,
            logger=self.logger,
        )
        self.clipboard_monitor.start(skip_current=True)
        self.clipboard_monitor.set_enabled(self.config.clipboard_enabled)

    def _show_startup_notices(self) -> None:
        """汇总启动阶段的问题并提示一次。"""
        notices = list(self._startup_notices)
        if self.config.issues:
            notices.extend(self.config.issues)

        if self.config.save_docx and importlib.util.find_spec("docx") is None:
            notices.append(
                "未安装 python-docx，DOCX 自动保存将跳过（TXT/JSON 仍正常）。"
                "安装命令：pip install python-docx"
            )
        if self.config.provider == "anthropic":
            if importlib.util.find_spec("anthropic") is None:
                notices.append(
                    "未安装 anthropic，AI 功能暂不可用。安装命令："
                    "pip install anthropic"
                )
        elif importlib.util.find_spec("requests") is None:
            notices.append(
                "未安装 requests，OpenAI 兼容接口暂不可用。安装命令："
                "pip install requests"
            )
        if self.config.word_sync_enabled and importlib.util.find_spec("win32com") is None:
            notices.append(
                "未安装 pywin32，Word 后台实时同步不可用。安装命令："
                "pip install pywin32"
            )

        if notices:
            # 去重并限制长度，避免启动弹窗过于夸张。
            unique: list[str] = []
            for item in notices:
                if item and item not in unique:
                    unique.append(item)
            messagebox.showwarning(
                "启动提示",
                "\n".join(f"• {item}" for item in unique[:8]),
                parent=self.root,
            )
            for item in unique:
                self.logger.warning("启动提示：%s", item)

    # ==================================================================
    # 编辑器与章节
    # ==================================================================
    def _get_editor_text(self) -> str:
        return self.editor.get("1.0", "end-1c")

    def _set_editor_text(self, text: str) -> None:
        """程序化替换编辑区内容，不触发“修改”误判。"""
        self._suppress_modified = True
        try:
            self.editor.edit_separator()
            self.editor.delete("1.0", tk.END)
            if text:
                self.editor.insert("1.0", text)
            self.editor.edit_separator()
            self.editor.edit_modified(False)
        finally:
            self._suppress_modified = False
        self.editor.mark_set("insert", "1.0")
        self.editor.see("1.0")
        self._refresh_sections()
        self._update_counts()
        self._update_ai_scope()
        self.dirty = self._get_editor_text() != self.last_saved_text
        self._update_save_state()

    def _on_editor_modified(self, _event: tk.Event | None = None) -> None:
        if self._suppress_modified:
            self.editor.edit_modified(False)
            return
        if not self.editor.edit_modified():
            return
        self.editor.edit_modified(False)
        self.dirty = True
        self._update_counts()
        self._update_save_state()
        self._schedule_section_refresh()

    def _on_ctrl_s(self, _event: tk.Event) -> str:
        self._on_manual_save()
        return "break"

    def _on_ctrl_enter(self, _event: tk.Event) -> str:
        self._run_ai()
        return "break"

    def _schedule_section_refresh(self) -> None:
        if self._section_after_id is not None:
            try:
                self.root.after_cancel(self._section_after_id)
            except tk.TclError:
                pass
        self._section_after_id = self.root.after(350, self._refresh_sections)

    def _refresh_sections(self) -> None:
        self._section_after_id = None
        text = self._get_editor_text()
        try:
            self._sections = detect_sections(text)
        except Exception:
            self.logger.exception("章节识别失败")
            self._sections = []

        # 重新添加标题高亮标签。标签不改变正文，也不会写入文件。
        try:
            self.editor.tag_remove("section_heading", "1.0", tk.END)
            for section in self._sections:
                if not section.is_heading:
                    continue
                start = f"{section.start_line}.0"
                end = f"{section.start_line}.end"
                self.editor.tag_add("section_heading", start, end)
        except tk.TclError:
            pass
        if text.strip():
            categories = section_names(self._sections)
            self.section_overview_var.set(
                "识别章节：" + " · ".join(categories)
                if categories
                else "识别章节：未识别到标准章节标题"
            )
        else:
            self.section_overview_var.set("识别章节：暂无")
        self._update_current_section()
        self._update_ai_scope()

    def _update_current_section(self) -> None:
        if not self._sections:
            if hasattr(self, "section_var"):
                self.section_var.set("当前章节：其他")
            return
        try:
            line_no = int(self.editor.index("insert").split(".")[0])
        except (tk.TclError, ValueError):
            line_no = 1
        section = section_at_line(self._sections, line_no)
        self.section_var.set(f"当前章节：{section.category}")

    def _update_counts(self) -> None:
        text = self._get_editor_text()
        line_count = text.count("\n") + 1
        self.count_var.set(f"{format_size(len(text))} / {line_count} 行")

    def _update_ai_scope(self) -> None:
        try:
            ranges = self.editor.tag_ranges("sel")
            if ranges and len(ranges) >= 2:
                selected = self.editor.get(ranges[0], ranges[1])
                self.ai_scope_var.set(
                    f"处理范围：选中文本（{format_size(len(selected))}）"
                )
                return
        except tk.TclError:
            pass
        self.ai_scope_var.set(
            f"处理范围：全文（{format_size(len(self._get_editor_text()))}）"
        )

    # ==================================================================
    # 保存与自动保存
    # ==================================================================
    def _refresh_toolbar_interval_control(self) -> None:
        """把配置中的间隔同步到工具栏下拉框（含自定义值）。"""
        seconds = self.config.autosave_interval
        self.toolbar_interval_combo.configure(
            values=[
                f"{value} 秒" for value in autosave_interval_choices(seconds)
            ]
        )
        self.toolbar_interval_var.set(f"{seconds} 秒")

    def _on_autosave_interval_selected(self, _event=None) -> None:
        """工具栏下拉框：立即应用并写回 config.ini。"""
        try:
            seconds = int(self.toolbar_interval_var.get().split()[0])
        except (ValueError, IndexError):
            self._refresh_toolbar_interval_control()
            return

        self.config.autosave_interval = seconds
        write_failed = ""
        try:
            self.config.save()
        except OSError as exc:
            self.logger.exception("保存自动保存间隔失败")
            write_failed = str(exc)
        # save() 内部会调用 validate()，可能收敛越界值，因此重新读取。
        seconds = self.config.autosave_interval

        if hasattr(self, "set_interval_var"):
            self.set_interval_var.set(str(seconds))
        self._refresh_toolbar_interval_control()
        self._schedule_autosave()
        self._update_save_state()
        self.logger.info("自动保存间隔已更新：%d 秒", seconds)
        if write_failed:
            self._set_status(
                f"自动保存间隔已临时设为 {seconds} 秒，但配置写入失败：{write_failed}",
                "warning",
            )
        else:
            self._set_status(f"自动保存间隔已设为 {seconds} 秒。", "success")

    def _schedule_autosave(self) -> None:
        if self._autosave_after_id is not None:
            try:
                self.root.after_cancel(self._autosave_after_id)
            except tk.TclError:
                pass
        delay_ms = (
            max(AUTOSAVE_INTERVAL_MIN, self.config.autosave_interval) * 1000
        )
        self._autosave_after_id = self.root.after(delay_ms, self._autosave_tick)

    def _autosave_tick(self) -> None:
        self._autosave_after_id = None
        if self._closing:
            return
        try:
            text = self._get_editor_text()
            if text != self.last_saved_text:
                self._save_now(
                    source="autosave",
                    note="自动保存",
                    previous_text=self.last_saved_text,
                )
            else:
                if self.dirty:
                    self.dirty = False
                    self._update_save_state()
        except Exception:
            self.logger.exception("自动保存定时任务异常")
            self._set_status("自动保存出现异常，请手动保存并查看日志。", "danger")
        finally:
            self._update_save_state()
            if not self._closing:
                self._schedule_autosave()

    def _on_manual_save(self) -> None:
        ok = self._save_now(
            source="manual",
            note="手动保存",
            force=True,
            previous_text=self.last_saved_text,
            manual=True,
        )
        if ok:
            self._set_status("手动保存完成。", "success")

    def _save_now(
        self,
        *,
        source: str,
        note: str = "",
        force: bool = False,
        previous_text: str | None = None,
        manual: bool = False,
        quiet: bool = False,
        document_name: str | None = None,
    ) -> bool:
        """执行一次保存。

        返回 True 表示核心格式（TXT/JSON/DOCX 至少一种）成功写入；
        DOCX 失败、备份失败等非致命问题通过弹窗/状态栏提示。
        quiet=True 用于 Word 后台同步等自动流程，失败只写状态和日志，
        不弹 messagebox 抢走 Word 焦点。
        """
        if self._saving:
            return False
        if self._closing:
            # 允许退出流程调用，但避免再次进入。
            pass

        text = self._get_editor_text()
        before = self.last_saved_text if previous_text is None else previous_text
        changed = text != self.last_saved_text
        if not changed and not force:
            self.dirty = False
            self._update_save_state()
            if manual:
                self._set_status("内容没有变化，无需保存。", "info")
            return True

        self._saving = True
        version_record: VersionRecord | None = None
        version_error = ""
        effective_name = self._clean_document_name(
            self._document_name if document_name is None else document_name
        )
        try:
            diff = describe_text_change(before, text)
            version_note = note or ("手动保存" if manual else "自动保存")
            if changed:
                version_note = f"{version_note}；{diff}"

            if changed:
                try:
                    # 不直接使用缓存章节，避免用户刚输入、章节刷新尚未完成时
                    # 把旧章节结构写进版本元数据。
                    version_record = self.versions.create_version(
                        text,
                        source=source,
                        note=version_note,
                        sections=section_names(detect_sections(text)),
                        document_name=effective_name,
                    )
                except VersionError as exc:
                    version_error = str(exc)
                    self.logger.exception("创建版本失败：%s", exc)

            if version_record is not None:
                self.current_version_id = version_record.version_id

            result = self.storage.save_document(
                text,
                source=source,
                current_version_id=self.current_version_id,
                note=version_note,
                previous_text=before,
                document_name=effective_name,
            )

            # 版本失败但当前稿成功，仍视为“内容已保存”，但必须告知用户。
            if version_error:
                result.warnings.append("版本记录失败：" + version_error)
            if not result.success:
                self.dirty = True
                message = "；".join(result.errors) or "所有保存格式均失败。"
                self._set_status("保存失败：" + message, "danger")
                if not quiet:
                    self._notify_save_problem(
                        "保存失败", message, manual or not changed
                    )
                self.logger.error("保存失败：%s", message)
                return False

            self.last_saved_text = text
            self.last_saved_at = now_display()
            self.dirty = False
            self._last_save_problem = ""
            self._update_save_state()
            if version_record is not None or self.version_tree.get_children():
                self._refresh_versions(select_id=self.current_version_id)

            problems = result.errors + result.warnings
            if problems:
                message = "；".join(problems)
                self._set_status("已保存，但存在提示：" + message, "warning")
                if not quiet:
                    self._notify_save_problem(
                        "保存完成，但有提示", message, manual
                    )
                self.logger.warning("保存提示：%s", message)
            else:
                self._set_status(
                    f"已保存（{format_size(len(text))}，{len(result.saved_files)} 个文件）。",
                    "success",
                )
            return True
        except Exception as exc:
            self.logger.exception("保存流程异常")
            self.dirty = True
            self._update_save_state()
            self._set_status(f"保存异常：{exc}", "danger")
            if not quiet:
                self._notify_save_problem("保存异常", str(exc), True)
            return False
        finally:
            self._saving = False
            self._update_save_state()

    def _notify_save_problem(self, title: str, message: str, force: bool) -> None:
        """自动保存失败时避免每 20 秒弹一次，只提示到问题变化或手动操作为止。"""
        key = f"{title}|{message}"
        if not force and key == self._last_save_problem:
            return
        self._last_save_problem = key
        try:
            messagebox.showwarning(title, message, parent=self.root)
        except tk.TclError:
            pass

    def _update_save_state(self) -> None:
        try:
            if self.dirty:
                state = "助手稿：有未保存修改"
            elif self.last_saved_at:
                state = "助手稿：已保存"
            else:
                state = "助手稿：尚未保存"
            saved = f" · {self.last_saved_at[11:]}" if self.last_saved_at else ""
            self.save_state_var.set(f"{state}{saved}")
            self._update_source_context()
            self.save_state_label.configure(
                style="Warning.TLabel" if self.dirty else "Success.TLabel"
            )
        except (tk.TclError, AttributeError):
            pass

    # ==================================================================
    # 剪贴板
    # ==================================================================
    def _on_clipboard_toggle(self) -> None:
        enabled = self.clipboard_enabled_var.get()
        if hasattr(self, "clipboard_monitor"):
            self.clipboard_monitor.set_enabled(enabled)
        if hasattr(self, "set_clipboard_enabled_var"):
            self.set_clipboard_enabled_var.set(enabled)
        self._set_status(
            "剪贴板监听已开启。" if enabled else "剪贴板监听已暂停。",
            "info",
        )

    def _on_clipboard_text(self, text: str) -> None:
        """处理新剪贴板文本。

        防递归、防重复、防误覆盖：
        1. 程序自己导入 / 复制结果时设置 guard；
        2. 与当前稿相同或已包含的内容直接忽略；
        3. 替换/清空当前稿前先保存当前内容为版本；
        4. 自动模式下，大段且覆盖当前稿的剪贴板内容视为全文替换。
        """
        if self._closing or self._import_guard:
            return
        if not self.clipboard_enabled_var.get():
            return
        normalized = text.strip()
        if not normalized:
            return

        # 用户在 AI 输出框手动 Ctrl+C 时，不应把 AI 草稿自动塞进论文。
        # 同时覆盖“只复制了输出中的一部分”的情况。
        ai_visible = normalize_for_compare(self._get_ai_output())
        normalized_compare = normalize_for_compare(normalized)
        if ai_visible and normalized_compare and normalized_compare in ai_visible:
            if hasattr(self, "clipboard_monitor"):
                self.clipboard_monitor.mark_processed(text)
            self._set_status("忽略从 AI 输出区复制的内容。", "info")
            return

        current = self._get_editor_text()
        norm_current = normalize_for_compare(current)
        norm_new = normalize_for_compare(normalized)

        if not norm_new:
            return
        if norm_current == norm_new or norm_new in norm_current:
            self._set_status("剪贴板内容已在当前稿中，已忽略重复导入。", "info")
            return

        mode = self.config.clipboard_mode
        if not norm_current:
            action = "replace"
        elif mode == "append":
            action = "append"
        elif mode == "replace":
            action = "replace"
        elif mode == "ask":
            choice = messagebox.askyesnocancel(
                "剪贴板内容",
                f"检测到 {format_size(len(normalized))} 剪贴板文本。\n\n"
                "是：替换当前全文\n否：追加到文末\n取消：忽略",
                parent=self.root,
            )
            if choice is None:
                return
            action = "replace" if choice else "append"
        else:
            # auto：新内容包含当前稿，视为用户复制了整篇新稿；
            # 或者剪贴板篇幅远大于当前稿，也按全文导入处理。
            if norm_current in norm_new:
                action = "replace"
            elif len(norm_new) > max(1000, len(norm_current) * 2):
                action = "replace"
            else:
                action = "append"

        self._import_guard = True
        try:
            if action == "replace":
                if current and current != self.last_saved_text:
                    if not self._save_now(
                        source="clipboard_before",
                        note="剪贴板替换前自动快照",
                        previous_text=self.last_saved_text,
                    ):
                        if not messagebox.askyesno(
                            "保存失败",
                            "替换前的当前稿保存失败。仍要使用剪贴板内容替换吗？"
                            "未保存的修改可能只能从版本记录恢复。",
                            parent=self.root,
                        ):
                            return
                self._set_editor_text(normalized)
                self.dirty = True
                self.logger.info("剪贴板替换全文：%d 字符", len(normalized))
                saved = self._save_now(
                    source="clipboard",
                    note="剪贴板替换全文",
                    previous_text=self.last_saved_text,
                )
                if saved:
                    self._set_status(
                        f"已用剪贴板内容替换全文并保存"
                        f"（{format_size(len(normalized))}）。",
                        "success",
                    )
                else:
                    self._set_status(
                        "剪贴板内容已载入，但自动保存失败，请手动保存。", "danger"
                    )
            else:
                add_prefix = ""
                if current:
                    if current.endswith("\n\n"):
                        add_prefix = ""
                    elif current.endswith("\n"):
                        add_prefix = "\n"
                    else:
                        add_prefix = "\n\n"
                self._suppress_modified = True
                try:
                    self.editor.edit_separator()
                    self.editor.insert(tk.END, add_prefix + normalized)
                    self.editor.edit_separator()
                    self.editor.edit_modified(False)
                finally:
                    self._suppress_modified = False
                self.dirty = True
                self.editor.see(tk.END)
                self._update_counts()
                self._refresh_sections()
                self.logger.info("剪贴板追加：%d 字符", len(normalized))
                saved = self._save_now(
                    source="clipboard",
                    note="剪贴板追加",
                    previous_text=self.last_saved_text,
                )
                if saved:
                    self._set_status(
                        f"已追加并保存剪贴板内容"
                        f"（{format_size(len(normalized))}）。",
                        "success",
                    )
                else:
                    self._set_status(
                        "剪贴板内容已追加，但自动保存失败，请手动保存。", "danger"
                    )
        except Exception:
            self.logger.exception("处理剪贴板内容失败")
            self._set_status("处理剪贴板内容失败，详见日志。", "danger")
        finally:
            self._import_guard = False

    # ==================================================================
    # Word / 导入 / 导出
    # ==================================================================
    def _read_word_document(self) -> None:
        if self.word_reading:
            return
        self.word_reading = True
        self.word_button.state(["disabled"])
        if hasattr(self, "word_read_button"):
            self.word_read_button.state(["disabled"])
        self._set_status("正在通过 COM 读取当前 Word 文档…", "info")

        def worker() -> None:
            try:
                document = read_active_word_document_info()
                self._result_queue.put(("word_ok", document))
            except WordReaderError as exc:
                self._result_queue.put(("word_error", str(exc)))
            except Exception as exc:
                self._result_queue.put(("word_error", f"读取 Word 失败：{exc}"))

        threading.Thread(target=worker, name="word-reader", daemon=True).start()

    def _finish_word_read(self, document: ActiveWordDocument) -> None:
        self.word_reading = False
        self.word_button.state(["!disabled"])
        if hasattr(self, "word_read_button"):
            self.word_read_button.state(["!disabled"])
        self.logger.info("COM 读取 Word 成功：%d 字符", len(document.text))
        self._import_external_text(
            document.text,
            origin="Word 读取",
            source="word",
            document_name=document.name or document.full_name,
        )

    # ------------------------------------------------------------------
    # Word 后台实时同步
    # ------------------------------------------------------------------
    def _on_word_toolbar_action(self) -> None:
        """兼容旧入口：后台同步开启时重锁，否则执行手动读取。"""
        if self.config.word_sync_enabled:
            self._relock_word_document()
        else:
            self._read_word_document()

    def _lock_current_word_document(self) -> None:
        """锁定当前打开的 Word 文档；未开启后台同步时先自动开启。"""
        if not self.config.word_sync_enabled:
            self.word_sync_enabled_var.set(True)
            self._on_word_sync_toggle()
        self._relock_word_document()

    def _on_word_sync_toggle(self) -> None:
        enabled = self.word_sync_enabled_var.get()
        self._apply_word_sync_runtime(enabled)
        try:
            self.config.save()
        except OSError as exc:
            self.logger.exception("保存 Word 同步开关失败")
            self._set_status(f"Word 同步开关已临时生效，但配置写入失败：{exc}", "warning")
        self._set_status(
            "Word 后台同步已开启。" if enabled else "Word 后台同步已关闭。",
            "info",
        )

    def _apply_word_sync_runtime(self, enabled: bool) -> None:
        """在运行中应用 Word 同步开关（不负责写 config.ini）。"""
        self.config.word_sync_enabled = bool(enabled)
        self.word_sync_enabled_var.set(bool(enabled))
        if hasattr(self, "set_word_sync_enabled_var"):
            self.set_word_sync_enabled_var.set(bool(enabled))
        self._sync_word_toolbar_controls()

        if enabled:
            if self.word_sync_monitor is None or not self.word_sync_monitor.is_running:
                self._start_word_sync_monitor()
            else:
                self.word_sync_monitor.set_interval_ms(self.config.word_sync_poll_ms)
        else:
            self._stop_word_sync_monitor(flush=True)
        self._sync_word_toolbar_controls()

    def _start_word_sync_monitor(self) -> None:
        if not self.config.word_sync_enabled or self._closing:
            self._update_word_sync_display(None)
            return
        if self.word_sync_monitor is not None and self.word_sync_monitor.is_running:
            self.word_sync_monitor.set_interval_ms(self.config.word_sync_poll_ms)
            return

        self._word_sync_session += 1
        session = self._word_sync_session
        self._word_sync_state = None
        self._word_sync_last_text = None
        self._word_sync_document_name = ""
        self._word_sync_logged_document = ""
        self.word_sync_monitor = WordSyncMonitor(
            poll_interval_ms=self.config.word_sync_poll_ms,
            on_snapshot=lambda snapshot: self._result_queue.put(
                ("word_sync_snapshot", (session, snapshot))
            ),
            on_state=lambda state: self._result_queue.put(
                ("word_sync_state", (session, state))
            ),
            logger=self.logger,
        )
        self.word_sync_monitor.start()
        self._update_word_sync_display(
            WordSyncState(
                code=STATUS_WAITING_WORD,
                message="正在连接已打开的 Word…",
            )
        )
        self._sync_word_toolbar_controls()
        self.logger.info("Word 后台同步已启用，轮询间隔=%d ms", self.config.word_sync_poll_ms)

    def _stop_word_sync_monitor(self, *, flush: bool = True) -> None:
        """停止后台线程；可选先把当前镜像保存为正式稿。"""
        self._word_sync_session += 1
        monitor = self.word_sync_monitor
        self.word_sync_monitor = None
        was_active = monitor is not None
        if monitor is not None:
            try:
                monitor.stop()
            except Exception:
                self.logger.exception("停止 Word 后台同步线程失败")
        self._word_sync_last_text = None
        self._word_sync_state = None
        if (
            flush
            and was_active
            and not self._closing
            and self._get_editor_text() != self.last_saved_text
        ):
            self._save_now(
                source="word_sync",
                note="停止 Word 后台同步前保存",
                previous_text=self.last_saved_text,
                quiet=True,
            )
        # Word 停止后，文件监视不再需要让位；补上期间挂起的那一份快照。
        if not self._closing:
            self._apply_pending_docx_watch_snapshot()
        self._update_word_sync_display(None)
        self._sync_word_toolbar_controls()

    def _sync_word_toolbar_controls(self) -> None:
        enabled = bool(self.config.word_sync_enabled)
        target_text = "重新锁定 Word" if enabled else "读取 Word"
        try:
            self.word_button.configure(text=target_text)
            if enabled:
                self.word_button.state(["!disabled"])
        except (tk.TclError, AttributeError):
            pass
        if hasattr(self, "word_read_button"):
            self.word_read_button.state(
                ["disabled"] if self.word_reading else ["!disabled"]
            )
        if hasattr(self, "word_relock_button"):
            self.word_relock_button.state(["!disabled"])

    def _update_word_sync_display(self, state: WordSyncState | None) -> None:
        """更新工具栏和设置页的 Word 同步状态，不弹窗。"""
        if not hasattr(self, "word_sync_status_var"):
            return

        if not self.config.word_sync_enabled:
            short = "未开启"
            detail = "Word 后台同步已关闭。"
            color = COLORS["muted"]
        elif state is None:
            short = "等待连接"
            detail = "Word 后台同步正在启动…"
            color = COLORS["muted"]
        elif state.code == STATUS_LOCKED:
            name = state.document_name or "Word 文档"
            short_name = name if len(name) <= 32 else name[:31] + "…"
            short = f"已锁定 · {short_name}"
            detail = f"{state.message}\n只同步 Word 正文；最小化后继续。"
            color = COLORS["success"]
        elif state.code == STATUS_WAITING_WORD:
            short = "等待 Word 启动"
            detail = state.message
            color = COLORS["warning"]
        elif state.code == STATUS_WAITING_DOCUMENT:
            short = "等待 Word 文档"
            detail = state.message
            color = COLORS["warning"]
        elif state.code == STATUS_PAUSED:
            short = "已暂停"
            detail = state.message
            color = COLORS["warning"]
        else:
            short = "读取异常"
            detail = state.message or "Word 后台同步读取失败。"
            color = COLORS["danger"]

        try:
            self.word_sync_status_var.set(short)
            self.word_status_dot.configure(foreground=color)
            self.word_sync_status_label.configure(foreground=color)
        except (tk.TclError, AttributeError):
            pass
        if hasattr(self, "word_sync_detail_var"):
            try:
                self.word_sync_detail_var.set(detail)
            except tk.TclError:
                pass
        self._sync_word_toolbar_controls()
        self._update_source_context()

    def _handle_word_sync_state(
        self, session: int, state: WordSyncState
    ) -> None:
        if session != self._word_sync_session or self._closing:
            return
        previous = self._word_sync_state
        self._word_sync_state = state
        if state.document_name:
            self._word_sync_document_name = state.document_name
        self._update_word_sync_display(state)

        # 只在状态发生明显变化时更新底部状态栏，避免每 2 秒刷屏。
        previous_code = previous.code if previous else ""
        lock_lost = (
            previous_code == STATUS_LOCKED
            and state.code != STATUS_LOCKED
        )
        if state.code == STATUS_LOCKED and previous_code != STATUS_LOCKED:
            self._set_status(
                f"Word 后台同步已锁定：{state.document_name or 'Word 文档'}。",
                "success",
            )
            self.logger.info(
                "Word 后台同步锁定文档：%s",
                state.document_name or state.document_key,
            )
        elif state.is_problem and previous_code not in {STATUS_PAUSED, STATUS_ERROR}:
            self._set_status(
                "Word 后台同步：" + state.message,
                "warning" if state.code == STATUS_PAUSED else "danger",
            )
        elif lock_lost:
            self._set_status(
                "Word 后台同步已暂停：" + state.message, "warning"
            )

        # Word 关闭、锁定文档消失或出现异常前，把最后的镜像正式落盘。
        if (
            (lock_lost or (state.is_problem and previous_code not in {STATUS_PAUSED, STATUS_ERROR}))
            and self._word_sync_last_text is not None
            and self._get_editor_text() != self.last_saved_text
        ):
            self._save_now(
                source="word_sync",
                note=f"Word 同步暂停前保存（{state.message}）",
                previous_text=self.last_saved_text,
                quiet=True,
            )

        # Word 解除锁定后，把期间挂起的文件监视快照补镜像一次。
        if lock_lost:
            self._apply_pending_docx_watch_snapshot()

    def _handle_word_sync_snapshot(
        self, session: int, snapshot: WordDocumentSnapshot
    ) -> None:
        if (
            session != self._word_sync_session
            or self._closing
            or not self.config.word_sync_enabled
        ):
            return

        incoming = snapshot.text
        current = self._get_editor_text()
        if snapshot.document_key != self._word_sync_logged_document:
            self.logger.info(
                "Word 后台同步文档：%s（%s）",
                snapshot.name,
                snapshot.full_name,
            )
            self._word_sync_logged_document = snapshot.document_key

        # 先把 Word 最新内容写入轻量恢复快照，防止程序异常退出时丢失。
        try:
            self.storage.save_word_sync_recovery(
                incoming,
                document_key=snapshot.document_key,
                document_name=snapshot.name,
                captured_at=snapshot.captured_at,
            )
            self._word_sync_recovery_meta = {
                "document_name": snapshot.name,
                "captured_at": snapshot.captured_at,
                "char_count": len(incoming),
                "text": incoming,
            }
            self._update_word_recovery_info_from_snapshot(snapshot)
        except Exception as exc:
            # 恢复快照是附加保护层；即使写失败，也不能阻止正常镜像和保存。
            self.logger.exception("写入 Word 恢复快照失败")
            self._set_status(f"Word 恢复快照写入失败：{exc}", "warning")

        if current == incoming:
            self._word_sync_last_text = incoming
            self._word_sync_document_name = snapshot.name
            self._document_name = self._clean_document_name(snapshot.name)
            if hasattr(self, "word_sync_detail_var"):
                self.word_sync_detail_var.set(
                    f"已锁定：{snapshot.name} · {format_size(len(incoming))} · "
                    f"最近同步 {now_display()}"
                )
            return

        first_sync = self._word_sync_last_text is None
        local_diverged = (
            self._word_sync_last_text is not None
            and current != self._word_sync_last_text
        )
        unsaved_local = current != self.last_saved_text

        # 始终镜像，但先给本地/AI 改动留一条版本退路。
        if current.strip() and (
            (local_diverged and unsaved_local) or (first_sync and unsaved_local)
        ):
            self._save_now(
                source="word_sync_before",
                note="Word 后台同步覆盖前快照",
                previous_text=self.last_saved_text,
                quiet=True,
            )
        elif current.strip() and first_sync:
            # 当前稿已经保存过，仍为第一次 Word 覆盖生成一个轻量版本标记；
            # VersionManager 会对与最新版本相同的内容自动去重。
            try:
                record = self.versions.create_version(
                    current,
                    source="word_sync_before",
                    note="Word 后台首次镜像前快照",
                    sections=section_names(self._sections),
                    document_name=self._document_name,
                )
                if record is not None:
                    self.current_version_id = record.version_id
                    self._refresh_versions(select_id=self.current_version_id)
            except VersionError as exc:
                self.logger.warning("Word 覆盖前版本记录失败：%s", exc)

        self._mirror_word_text(incoming)
        self._word_sync_last_text = incoming
        self._word_sync_document_name = snapshot.name
        self._document_name = self._clean_document_name(snapshot.name)
        if hasattr(self, "word_sync_detail_var"):
            self.word_sync_detail_var.set(
                f"已锁定：{snapshot.name} · {format_size(len(incoming))} · "
                f"最近同步 {now_display()}"
            )

    def _mirror_word_text(self, text: str) -> None:
        """Word 后台镜像专用：非模态替换全文并尽量保持光标/滚动位置。"""
        try:
            old_index = self.editor.index("insert")
            old_line, old_col = (int(part) for part in old_index.split("."))
            old_yview = self.editor.yview()[0]
        except (tk.TclError, ValueError):
            old_line, old_col, old_yview = 1, 0, 0.0

        self._suppress_modified = True
        try:
            self.editor.edit_separator()
            self.editor.delete("1.0", tk.END)
            if text:
                self.editor.insert("1.0", text)
            self.editor.edit_separator()
            self.editor.edit_modified(False)
        finally:
            self._suppress_modified = False

        total_lines = max(1, text.count("\n") + 1)
        target_line = min(max(1, old_line), total_lines)
        try:
            self.editor.mark_set("insert", f"{target_line}.{old_col}")
        except tk.TclError:
            self.editor.mark_set("insert", f"{target_line}.0")
        try:
            self.editor.yview_moveto(old_yview)
        except tk.TclError:
            pass
        self.dirty = self._get_editor_text() != self.last_saved_text
        self._update_counts()
        self._refresh_sections()
        self._update_ai_scope()
        self._update_save_state()

    def _relock_word_document(self) -> None:
        if not self.config.word_sync_enabled:
            self._set_status("请先开启“后台同步 Word”。", "info")
            return
        if self.word_sync_monitor is None:
            self._start_word_sync_monitor()
            if self.word_sync_monitor is None:
                self._set_status(
                    "Word 同步未能启动，请确认已安装 pywin32 并检查日志。",
                    "danger",
                )
                return
        if (
            self._word_sync_last_text is not None
            and self._get_editor_text() != self.last_saved_text
        ):
            self._save_now(
                source="word_sync_before",
                note="重新锁定 Word 文档前快照",
                previous_text=self.last_saved_text,
                quiet=True,
            )
        self._word_sync_last_text = None
        self._word_sync_state = None
        self._word_sync_document_name = ""
        self.word_sync_monitor.relock()
        self._update_word_sync_display(
            WordSyncState(
                code=STATUS_WAITING_DOCUMENT,
                message="等待锁定 Word 当前活动文档…",
            )
        )
        self._set_status("正在重新锁定 Word 当前活动文档…", "info")

    def _update_word_recovery_info_from_snapshot(
        self, snapshot: WordDocumentSnapshot
    ) -> None:
        if not hasattr(self, "word_recovery_info_var"):
            return
        self.word_recovery_info_var.set(
            "最近 Word 快照："
            f"{snapshot.name} · {format_size(len(snapshot.text))} · "
            f"{self._short_time(snapshot.captured_at)}"
        )

    @staticmethod
    def _short_time(value: object) -> str:
        text = str(value or "")
        try:
            return datetime.fromisoformat(text).strftime("%m-%d %H:%M:%S")
        except (ValueError, TypeError):
            return text.replace("T", " ")[:19] or "未知时间"

    def _update_word_recovery_info(self) -> None:
        """读取并刷新设置页中的最近 Word 快照说明。"""
        if not hasattr(self, "word_recovery_info_var"):
            return
        try:
            payload = self.storage.load_word_sync_recovery()
        except (StorageError, CipherError) as exc:
            self._word_sync_recovery_meta = None
            self.word_recovery_info_var.set(f"最近 Word 快照：读取失败（{exc}）")
            return
        if not payload:
            self._word_sync_recovery_meta = None
            self.word_recovery_info_var.set("最近 Word 快照：暂无")
            return
        self._word_sync_recovery_meta = payload
        self.word_recovery_info_var.set(
            "最近 Word 快照："
            f"{payload.get('document_name') or 'Word 文档'} · "
            f"{format_size(int(payload.get('char_count') or 0))} · "
            f"{self._short_time(payload.get('captured_at'))}"
        )

    def _load_word_sync_recovery(self) -> None:
        try:
            payload = self.storage.load_word_sync_recovery()
        except (StorageError, CipherError) as exc:
            messagebox.showerror("读取失败", str(exc), parent=self.root)
            return
        if not payload:
            messagebox.showinfo(
                "没有快照", "尚未生成 Word 后台同步快照。", parent=self.root
            )
            return
        text = str(payload.get("text") or "")
        name = self._clean_document_name(payload.get("document_name"))
        name_label = name or "Word 文档"
        captured = self._short_time(payload.get("captured_at"))
        warning = ""
        if self.config.word_sync_enabled and self._word_sync_state is not None:
            warning = (
                "\n\n注意：Word 后台同步正在运行，若 Word 内容再次变化，"
                "刚载入的快照会被后续 Word 内容覆盖。"
            )
        if not messagebox.askyesno(
            "载入最近 Word 快照",
            f"最近快照来自：{name_label}\n时间：{captured}\n"
            f"字数：{format_size(len(text))}\n\n"
            "载入会替换左侧当前编辑区，并先保留现有内容版本。"
            f"{warning}\n\n继续吗？",
            parent=self.root,
        ):
            return
        if self._get_editor_text() != self.last_saved_text:
            if not self._save_now(
                source="word_sync_before",
                note="载入 Word 后台快照前保存",
                previous_text=self.last_saved_text,
                quiet=True,
            ):
                if not messagebox.askyesno(
                    "保存失败",
                    "当前稿保存失败，仍要用快照替换编辑区吗？",
                    parent=self.root,
                ):
                    return
        self._mirror_word_text(text)
        self._word_sync_last_text = text
        if name:
            self._document_name = name
        self.dirty = True
        saved = self._save_now(
            source="word_sync_recovery",
            note=f"载入 Word 后台快照（{captured}）",
            previous_text=self.last_saved_text,
            force=True,
        )
        if saved:
            self._set_status("已载入最近 Word 后台快照并保存。", "success")
        else:
            self._set_status("已载入 Word 快照，但保存失败。", "danger")
        self._update_word_recovery_info()

    # ------------------------------------------------------------------
    # 文件监视（WPS/任意 docx，只读磁盘文件，不调用 COM）
    # ------------------------------------------------------------------
    def _on_docx_watch_toolbar_action(self) -> None:
        """工具栏“监视 WPS/Word 文件…”：未运行时选择文件，运行中点击停止。"""
        active = (
            self.docx_watch_monitor is not None
            and self.docx_watch_monitor.is_running
        )
        self.logger.info(
            "文件监视：工具栏按钮被点击（当前%s）",
            "运行中" if active else "未运行",
        )
        if active:
            self.logger.info("文件监视：用户点击停止")
            self._stop_docx_watch_monitor(flush=True, save_config=True)
            self._set_status("文件监视已停止。", "info")
            return
        self.logger.info("文件监视：用户点击选择文件")
        self._choose_docx_watch_file()

    def _on_docx_watch_detect(self) -> None:
        """扫描 ~$ 锁文件，直接监视当前 WPS/Word 打开的文档。"""
        self.logger.info("文件监视：尝试检测当前打开的 WPS/Word 文档")
        found = find_open_docx(
            self._docx_watch_candidate_dirs(),
            allow_wps=self.config.wps_native_enabled,
            logger=self.logger,
        )
        if found is None:
            self.logger.info("文件监视：未检测到 ~$ 锁文件，改为手动选择")
            self._set_status(
                "未检测到正在打开的 WPS/Word 文档，请手动选择文件。",
                "warning",
            )
            self._choose_docx_watch_file()
            return
        self.logger.info("文件监视：检测到打开的目标 %s", found)
        self._start_docx_watch_with_path(str(found))

    def _docx_watch_candidate_dirs(self) -> list[Path]:
        """自动检测只扫描常见的顶层目录，避免大范围遍历。"""
        home = Path.home()
        candidates = [
            home / "Desktop",
            home / "OneDrive" / "Desktop",
            home / "Documents",
            home / "OneDrive" / "Documents",
        ]
        current = self.config.doc_watch_path.strip()
        if current:
            try:
                candidates.insert(0, Path(current).expanduser().parent)
            except OSError:
                pass
        seen: set[str] = set()
        result: list[Path] = []
        for candidate in candidates:
            try:
                resolved = candidate.expanduser().resolve()
            except OSError:
                continue
            key = str(resolved).casefold()
            if key in seen or not resolved.is_dir():
                continue
            seen.add(key)
            result.append(resolved)
        return result

    def _docx_watch_filetypes(self) -> list[tuple[str, str]]:
        if self.config.wps_native_enabled:
            return [
                ("WPS/Word 文档", "*.docx *.wps"),
                ("Word 文档", "*.docx"),
                ("WPS 文档", "*.wps"),
                ("所有文件", "*.*"),
            ]
        return [("Word 文档", "*.docx"), ("所有文件", "*.*")]

    def _resolve_docx_watch_path(self, path: str) -> str:
        """相对路径按 config.ini 所在目录解析，与 data_dir 的规则一致。"""
        candidate = Path(str(path or "").strip()).expanduser()
        if not candidate.is_absolute():
            candidate = self.config.config_path.parent / candidate
        try:
            return str(candidate.resolve())
        except OSError:
            return str(candidate.absolute())

    def _choose_docx_watch_file(self) -> str:
        """选择 .docx（实验开关开启时也含 .wps）并立即启动监视。"""
        self.logger.info("文件监视：打开文件选择框")
        title = "选择要监视的 docx 文件"
        if self.config.wps_native_enabled:
            title = "选择要监视的 docx / wps 文件"
        path = filedialog.askopenfilename(
            parent=self.root,
            title=title,
            filetypes=self._docx_watch_filetypes(),
        )
        if not path:
            self.logger.info("文件监视：用户取消选择")
            return ""
        self.logger.info("文件监视：用户选择 %s", path)
        return self._start_docx_watch_with_path(path)

    def _browse_docx_watch_path(self) -> None:
        """设置页“浏览…”：只更新路径；若已启用则立即重启监视。"""
        self.logger.info("文件监视：设置页打开文件选择框")
        title = "选择要监视的 docx 文件"
        if self.config.wps_native_enabled:
            title = "选择要监视的 docx / wps 文件"
        path = filedialog.askopenfilename(
            parent=self.root,
            title=title,
            filetypes=self._docx_watch_filetypes(),
        )
        if not path:
            self.logger.info("文件监视：设置页取消选择")
            return
        self.logger.info("文件监视：设置页选择 %s", path)
        resolved = self._resolve_docx_watch_path(path)
        self.set_docx_watch_path_var.set(resolved)
        if self.set_docx_watch_enabled_var.get():
            self._start_docx_watch_with_path(resolved)

    def _start_docx_watch_with_path(self, path: str) -> str:
        """校验并启动对指定文件的监视；返回最终路径（失败返回空串）。"""
        resolved = self._resolve_docx_watch_path(path)
        self.logger.info("文件监视：尝试启动 %s", resolved)
        error = validate_docx_watch_path(
            resolved,
            forbidden_dir=self.storage.data_dir,
            allow_wps=self.config.wps_native_enabled,
        )
        if error:
            self.logger.warning(
                "文件监视目标被拒绝：%s（%s）", resolved, error
            )
            messagebox.showerror("无法监视文件", error, parent=self.root)
            return ""

        # 切换目标前先把当前镜像保存，避免丢失尚未落盘的内容。
        if self._get_editor_text() != self.last_saved_text:
            self._save_now(
                source="doc_watch",
                note="切换文件监视目标前保存",
                previous_text=self.last_saved_text,
                quiet=True,
                document_name=(
                    self._docx_watch_document_name or self._document_name
                ),
            )

        self._stop_docx_watch_monitor(flush=False)
        self.config.doc_watch_enabled = True
        self.config.doc_watch_path = resolved
        self.set_docx_watch_enabled_var.set(True)
        self.set_docx_watch_path_var.set(resolved)
        self._start_docx_watch_monitor(path=resolved)
        try:
            self.config.save()
        except OSError as exc:
            self.logger.exception("保存文件监视配置失败")
            self._set_status(
                f"文件监视已启动，但配置写入失败：{exc}", "warning"
            )
        self.logger.info(
            "文件监视：已启动 %s（模式=%s）",
            resolved,
            Path(resolved).suffix.lower() or "unknown",
        )
        self._set_status(
            f"开始监视：{Path(resolved).name}。在 WPS 中修改后请按 Ctrl+S；"
            "未保存内容不会同步。",
            "info",
        )
        return resolved

    def _on_docx_watch_toggle(self) -> None:
        """设置页开关：启用时必须有合法路径。"""
        enabled = self.set_docx_watch_enabled_var.get()
        path = self.set_docx_watch_path_var.get().strip()
        if enabled and not path:
            path = self._choose_docx_watch_file()
            if not path:
                self.set_docx_watch_enabled_var.set(False)
                return
        if enabled:
            path = self._resolve_docx_watch_path(path)
            self.logger.info("文件监视：设置页启用，路径=%s", path)
            error = validate_docx_watch_path(
                path,
                forbidden_dir=self.storage.data_dir,
                allow_wps=self.config.wps_native_enabled,
            )
            if error:
                self.logger.warning(
                    "文件监视目标被拒绝（设置页）：%s（%s）", path, error
                )
                messagebox.showerror("无法监视文件", error, parent=self.root)
                self.set_docx_watch_enabled_var.set(False)
                return
            self.set_docx_watch_path_var.set(path)
        else:
            self.logger.info("文件监视：设置页关闭")

        self._apply_docx_watch_runtime(enabled, path=path)
        self.config.doc_watch_enabled = bool(enabled)
        if path:
            self.config.doc_watch_path = path
        try:
            self.config.save()
        except OSError as exc:
            self.logger.exception("保存文件监视开关失败")
            self._set_status(
                f"文件监视开关已临时生效，但配置写入失败：{exc}", "warning"
            )

    def _apply_docx_watch_runtime(
        self, enabled: bool, *, path: str = ""
    ) -> None:
        """在运行中应用文件监视开关（不负责写 config.ini）。"""
        self.config.doc_watch_enabled = bool(enabled)
        if path:
            self.config.doc_watch_path = path
        if hasattr(self, "set_docx_watch_enabled_var"):
            self.set_docx_watch_enabled_var.set(bool(enabled))
        if hasattr(self, "set_docx_watch_path_var") and path:
            self.set_docx_watch_path_var.set(path)

        if enabled:
            target = path or self.config.doc_watch_path
            if not target:
                self._update_docx_watch_display(
                    DocxWatchState(
                        code=DOCX_STATUS_IDLE,
                        message="文件：未选择监视文件",
                    )
                )
                self._sync_wps_backup_runtime()
                return
            current = (
                self.docx_watch_monitor.current_path
                if self.docx_watch_monitor is not None
                else ""
            )
            target_resolved = self._resolve_docx_watch_path(target)
            if (
                self.docx_watch_monitor is not None
                and self.docx_watch_monitor.is_running
                and current == target_resolved
            ):
                self.docx_watch_monitor.set_interval_ms(
                    self.config.doc_watch_interval_ms
                )
                self.docx_watch_monitor.set_stale_warn_minutes(
                    self.config.doc_watch_stale_warn_minutes
                )
                self._sync_wps_backup_runtime(target_resolved)
            else:
                if self.docx_watch_monitor is not None:
                    self._stop_docx_watch_monitor(flush=True)
                self._start_docx_watch_monitor(path=target_resolved)
        else:
            self._stop_docx_watch_monitor(flush=True)
        self._sync_docx_watch_toolbar_controls()

    def _start_docx_watch_monitor(self, *, path: str | None = None) -> None:
        target = (path or self.config.doc_watch_path).strip()
        if not self.config.doc_watch_enabled or not target or self._closing:
            self._update_docx_watch_display(
                DocxWatchState(code=DOCX_STATUS_IDLE, message="文件：未监视")
            )
            return
        if (
            self.docx_watch_monitor is not None
            and self.docx_watch_monitor.is_running
        ):
            self.docx_watch_monitor.set_interval_ms(
                self.config.doc_watch_interval_ms
            )
            self.docx_watch_monitor.set_stale_warn_minutes(
                self.config.doc_watch_stale_warn_minutes
            )
            self._sync_wps_backup_runtime(target)
            return

        error = validate_docx_watch_path(
            target,
            forbidden_dir=self.storage.data_dir,
            allow_wps=self.config.wps_native_enabled,
        )
        if error:
            self.logger.warning(
                "文件监视启动被拒绝：%s（%s）", target, error
            )
            self._update_docx_watch_display(
                DocxWatchState(
                    code=DOCX_STATUS_ERROR, message=error, path=target
                )
            )
            return

        self._docx_watch_session += 1
        session = self._docx_watch_session
        self._docx_watch_state = None
        self._docx_watch_last_text = None
        self._docx_watch_document_name = ""
        self._docx_watch_logged_path = ""
        self._docx_watch_pending_snapshot = None
        self.docx_watch_monitor = DocxWatchMonitor(
            poll_interval_ms=self.config.doc_watch_interval_ms,
            stale_warn_minutes=self.config.doc_watch_stale_warn_minutes,
            forbidden_dir=self.storage.data_dir,
            allow_wps=self.config.wps_native_enabled,
            on_snapshot=lambda snapshot: self._result_queue.put(
                ("docx_watch_snapshot", (session, snapshot))
            ),
            on_state=lambda state: self._result_queue.put(
                ("docx_watch_state", (session, state))
            ),
            logger=self.logger,
        )
        if not self.docx_watch_monitor.set_path(target):
            self.docx_watch_monitor = None
            self._update_docx_watch_display(
                DocxWatchState(
                    code=DOCX_STATUS_ERROR,
                    message="无法监视该文件。",
                    path=target,
                )
            )
            return
        self.docx_watch_monitor.start()
        self._sync_wps_backup_runtime(target)
        self._sync_docx_watch_toolbar_controls()
        self.logger.info(
            "文件监视已启用：%s（轮询 %d ms）",
            target,
            self.config.doc_watch_interval_ms,
        )

    def _stop_docx_watch_monitor(
        self, *, flush: bool = True, save_config: bool = False
    ) -> None:
        """停止文件监视线程；可选先保存当前镜像。"""
        self._docx_watch_session += 1
        monitor = self.docx_watch_monitor
        self.docx_watch_monitor = None
        was_active = monitor is not None
        self.logger.info(
            "文件监视：停止 %s",
            monitor.current_path if monitor is not None else "（无）",
        )
        if monitor is not None:
            try:
                monitor.stop()
            except Exception:
                self.logger.exception("停止文件监视线程失败")
        self._docx_watch_last_text = None
        self._docx_watch_state = None
        self._docx_watch_pending_snapshot = None
        self._stop_wps_backup_watcher()
        if (
            flush
            and was_active
            and not self._closing
            and self._get_editor_text() != self.last_saved_text
        ):
            self._save_now(
                source="doc_watch",
                note="停止文件监视前保存",
                previous_text=self.last_saved_text,
                quiet=True,
                document_name=(
                    self._docx_watch_document_name or self._document_name
                ),
            )
        if save_config:
            self.config.doc_watch_enabled = False
            if hasattr(self, "set_docx_watch_enabled_var"):
                self.set_docx_watch_enabled_var.set(False)
            try:
                self.config.save()
            except OSError as exc:
                self.logger.exception("保存文件监视配置失败：%s", exc)
        self._update_docx_watch_display(
            DocxWatchState(code=DOCX_STATUS_IDLE, message="文件：未监视")
        )
        self._sync_docx_watch_toolbar_controls()

    def _sync_docx_watch_toolbar_controls(self) -> None:
        active = (
            self.docx_watch_monitor is not None
            and self.docx_watch_monitor.is_running
        )
        try:
            self.docx_watch_button.configure(
                text="停止监视" if active else "开始监视"
            )
        except (tk.TclError, AttributeError):
            pass

    def _update_docx_watch_display(
        self, state: DocxWatchState | None
    ) -> None:
        """更新工具栏按钮、底部状态栏和设置页说明。"""
        if not hasattr(self, "docx_watch_status_var"):
            return

        if not self.config.doc_watch_enabled:
            short = "文件监视：未启用"
            detail = "文件监视：未启用"
            style = "Muted.TLabel"
        elif state is None:
            short = "文件：等待读取…"
            detail = "文件监视正在启动…"
            style = "Muted.TLabel"
        else:
            short = state.message
            detail = state.message
            if state.path:
                detail += f"\n路径：{state.path}"
            if state.code == DOCX_STATUS_OK:
                stamp = datetime.fromtimestamp(state.last_mtime).strftime("%H:%M") if state.last_mtime else "未知"
                short = f"文件监视：正常 · 轮询 {self.config.doc_watch_interval_ms / 1000:g} 秒 · 文件修改 {stamp}"
                style = "Success.TLabel"
            elif state.code in {DOCX_STATUS_STALE, DOCX_STATUS_PAUSED}:
                style = "Warning.TLabel"
            elif state.code == DOCX_STATUS_ERROR:
                style = "Danger.TLabel"
            else:
                style = "Muted.TLabel"

        try:
            self.docx_watch_status_var.set(short)
            self.docx_watch_status_label.configure(style=style)
        except (tk.TclError, AttributeError):
            pass
        if hasattr(self, "docx_watch_detail_var"):
            try:
                self.docx_watch_detail_var.set(detail)
            except tk.TclError:
                pass
        self._sync_docx_watch_toolbar_controls()
        self._update_source_context()

    def _handle_docx_watch_state(
        self, session: int, state: DocxWatchState
    ) -> None:
        if (
            session != self._docx_watch_session
            or self._closing
            or not self.config.doc_watch_enabled
        ):
            return
        previous = self._docx_watch_state
        self._docx_watch_state = state
        if state.path:
            self._docx_watch_document_name = Path(state.path).name
        self._update_docx_watch_display(state)

        previous_code = previous.code if previous else ""
        if (
            state.code == DOCX_STATUS_OK
            and previous_code
            in {
                "",
                DOCX_STATUS_IDLE,
                DOCX_STATUS_WAITING,
                DOCX_STATUS_READING,
            }
        ):
            name = Path(state.path).name if state.path else "文件"
            self._set_status(f"文件监视已就绪：{name}", "success")
        elif state.code == DOCX_STATUS_STALE and previous_code != DOCX_STATUS_STALE:
            self._set_status(state.message, "warning")
        elif (
            state.code in {DOCX_STATUS_PAUSED, DOCX_STATUS_ERROR}
            and previous_code != state.code
        ):
            self._set_status(
                state.message,
                "warning" if state.code == DOCX_STATUS_PAUSED else "danger",
            )
            if (
                self._docx_watch_last_text is not None
                and self._get_editor_text() != self.last_saved_text
            ):
                self._save_now(
                    source="doc_watch",
                    note=f"文件监视暂停前保存（{state.message}）",
                    previous_text=self.last_saved_text,
                    quiet=True,
                    document_name=(
                        self._docx_watch_document_name or self._document_name
                    ),
                )

    def _word_sync_is_locked(self) -> bool:
        """Word 后台同步已锁定文档时，文件监视只更新状态、不抢编辑区。"""
        return (
            bool(self.config.word_sync_enabled)
            and self._word_sync_state is not None
            and self._word_sync_state.code == STATUS_LOCKED
        )

    def _handle_docx_watch_snapshot(
        self, session: int, snapshot: DocxWatchSnapshot
    ) -> None:
        if (
            session != self._docx_watch_session
            or self._closing
            or not self.config.doc_watch_enabled
        ):
            return
        if self._word_sync_is_locked():
            self._docx_watch_pending_snapshot = snapshot
            self.logger.info(
                "Word 同步已锁定，文件监视暂不镜像：%s", snapshot.name
            )
            return
        self._apply_docx_watch_snapshot(snapshot)

    def _apply_pending_docx_watch_snapshot(self) -> None:
        """Word 解除锁定后，把期间挂起的文件快照补镜像一次。"""
        snapshot = self._docx_watch_pending_snapshot
        if snapshot is None or self._closing:
            return
        self._docx_watch_pending_snapshot = None
        if not self.config.doc_watch_enabled:
            return
        self._apply_docx_watch_snapshot(snapshot)

    def _apply_docx_watch_snapshot(self, snapshot: DocxWatchSnapshot) -> None:
        """把文件内容镜像到编辑区，并立即保存为正式稿。"""
        if self._word_sync_is_locked():
            self._docx_watch_pending_snapshot = snapshot
            return
        self._docx_watch_pending_snapshot = None

        # 若编辑区刚载入了比磁盘文件更新的 WPS 草稿，先不要用较旧的
        # 已保存内容覆盖；等 WPS 真正保存（文件 mtime 变新）后再接管。
        if self._wps_backup_last_ts and snapshot.mtime < self._wps_backup_last_ts:
            self.logger.info(
                "磁盘文件早于已载入的 WPS 草稿，暂不覆盖编辑区：%s",
                snapshot.name,
            )
            return

        # 磁盘文件成为权威内容后，不再显示“草稿”标记。
        self._clear_wps_backup_status()

        incoming = snapshot.text
        current = self._get_editor_text()
        if snapshot.path != self._docx_watch_logged_path:
            self.logger.info(
                "文件监视目标：%s（%s）", snapshot.name, snapshot.path
            )
            self._docx_watch_logged_path = snapshot.path

        # 先写轻量恢复快照，防止程序异常退出时丢失最近一次读取。
        try:
            self.storage.save_file_watch_recovery(
                incoming,
                document_key=snapshot.document_key,
                document_name=snapshot.name,
                captured_at=snapshot.captured_at,
                path=snapshot.path,
            )
            self._docx_watch_recovery_meta = {
                "document_name": snapshot.name,
                "document_key": snapshot.document_key,
                "path": snapshot.path,
                "captured_at": snapshot.captured_at,
                "char_count": len(incoming),
                "text": incoming,
            }
            self._update_docx_watch_recovery_info_from_snapshot(snapshot)
        except Exception as exc:
            self.logger.exception("写入文件监视恢复快照失败")
            self._set_status(f"文件快照写入失败：{exc}", "warning")

        if current == incoming:
            self._docx_watch_last_text = incoming
            self._docx_watch_document_name = snapshot.name
            self._document_name = self._clean_document_name(snapshot.name)
            return

        first_sync = self._docx_watch_last_text is None
        local_diverged = (
            self._docx_watch_last_text is not None
            and current != self._docx_watch_last_text
        )
        unsaved_local = current != self.last_saved_text

        # 始终镜像，但先给本地/AI 改动留一条版本退路。
        if current.strip() and (
            (local_diverged and unsaved_local)
            or (first_sync and unsaved_local)
        ):
            self._save_now(
                source="doc_watch_before",
                note="文件监视覆盖前快照",
                previous_text=self.last_saved_text,
                quiet=True,
                document_name=self._document_name,
            )
        elif current.strip() and first_sync:
            try:
                record = self.versions.create_version(
                    current,
                    source="doc_watch_before",
                    note="文件监视首次镜像前快照",
                    sections=section_names(self._sections),
                    document_name=self._document_name,
                )
                if record is not None:
                    self.current_version_id = record.version_id
                    self._refresh_versions(select_id=self.current_version_id)
            except VersionError as exc:
                self.logger.warning("文件覆盖前版本记录失败：%s", exc)

        self._mirror_word_text(incoming)
        self._docx_watch_last_text = incoming
        self._docx_watch_document_name = snapshot.name
        self._document_name = self._clean_document_name(snapshot.name)

        saved = self._save_now(
            source="doc_watch",
            note=f"文件监视：{snapshot.name}",
            previous_text=self.last_saved_text,
            quiet=True,
            document_name=snapshot.name,
        )
        if saved:
            self._set_status(
                f"已从文件镜像并保存：{snapshot.name}"
                f"（{format_size(len(incoming))}）",
                "success",
            )
        else:
            self._set_status(
                f"已镜像 {snapshot.name}，但保存失败，请检查数据目录。",
                "danger",
            )

    def _update_docx_watch_recovery_info_from_snapshot(
        self, snapshot: DocxWatchSnapshot
    ) -> None:
        if not hasattr(self, "docx_watch_recovery_info_var"):
            return
        self.docx_watch_recovery_info_var.set(
            "最近文件快照："
            f"{snapshot.name} · {format_size(len(snapshot.text))} · "
            f"{self._short_time(snapshot.captured_at)}"
        )

    def _update_docx_watch_recovery_info(self) -> None:
        """读取并刷新设置页中的最近文件监视快照说明。"""
        if not hasattr(self, "docx_watch_recovery_info_var"):
            return
        try:
            payload = self.storage.load_file_watch_recovery()
        except (StorageError, CipherError) as exc:
            self._docx_watch_recovery_meta = None
            self.docx_watch_recovery_info_var.set(
                f"最近文件快照：读取失败（{exc}）"
            )
            return
        if not payload:
            self._docx_watch_recovery_meta = None
            self.docx_watch_recovery_info_var.set("最近文件快照：暂无")
            return
        self._docx_watch_recovery_meta = payload
        self.docx_watch_recovery_info_var.set(
            "最近文件快照："
            f"{payload.get('document_name') or '文件'} · "
            f"{format_size(int(payload.get('char_count') or 0))} · "
            f"{self._short_time(payload.get('captured_at'))}"
        )

    def _load_docx_watch_recovery(self) -> None:
        try:
            payload = self.storage.load_file_watch_recovery()
        except (StorageError, CipherError) as exc:
            messagebox.showerror("读取失败", str(exc), parent=self.root)
            return
        if not payload:
            messagebox.showinfo(
                "没有快照",
                "尚未生成文件监视快照。",
                parent=self.root,
            )
            return
        text = str(payload.get("text") or "")
        name = self._clean_document_name(payload.get("document_name"))
        name_label = name or "文件"
        captured = self._short_time(payload.get("captured_at"))
        warning = ""
        if (
            self.config.doc_watch_enabled
            and self._docx_watch_state is not None
        ):
            warning = (
                "\n\n注意：文件监视正在运行，若目标文件再次保存，"
                "刚载入的快照会被后续内容覆盖。"
            )
        if not messagebox.askyesno(
            "载入最近文件快照",
            f"最近快照来自：{name_label}\n时间：{captured}\n"
            f"字数：{format_size(len(text))}\n\n"
            "载入会替换左侧当前编辑区，并先保留现有内容版本。"
            f"{warning}\n\n继续吗？",
            parent=self.root,
        ):
            return
        if self._get_editor_text() != self.last_saved_text:
            if not self._save_now(
                source="doc_watch_before",
                note="载入文件监视快照前保存",
                previous_text=self.last_saved_text,
                quiet=True,
                document_name=self._document_name,
            ):
                if not messagebox.askyesno(
                    "保存失败",
                    "当前稿保存失败，仍要用快照替换编辑区吗？",
                    parent=self.root,
                ):
                    return
        self._mirror_word_text(text)
        self._docx_watch_last_text = text
        if name:
            self._document_name = name
        self.dirty = True
        saved = self._save_now(
            source="doc_watch_recovery",
            note=f"载入文件监视快照（{captured}）",
            previous_text=self.last_saved_text,
            force=True,
        )
        if saved:
            self._set_status("已载入最近文件监视快照并保存。", "success")
        else:
            self._set_status("已载入文件快照，但保存失败。", "danger")
        self._update_docx_watch_recovery_info()

    # ------------------------------------------------------------------
    # 实验：WPS 本地备份快照（默认关闭，失败静默）
    # ------------------------------------------------------------------
    def _on_wps_backup_toggle(self) -> None:
        enabled = self.set_wps_backup_enabled_var.get()
        self.config.wps_backup_enabled = bool(enabled)
        if enabled and not (
            self.config.doc_watch_enabled and self.config.doc_watch_path
        ):
            self._set_status(
                "WPS 备份快照是实验功能，请先启用并选择文件监视目标。",
                "info",
            )
        self._sync_wps_backup_runtime()
        try:
            self.config.save()
        except OSError as exc:
            self.logger.exception("保存 WPS 备份开关失败")
            self._set_status(
                f"WPS 备份开关已临时生效，但配置写入失败：{exc}",
                "warning",
            )

    def _on_wps_native_toggle(self) -> None:
        enabled = self.set_wps_native_enabled_var.get()
        self.config.wps_native_enabled = bool(enabled)
        self.logger.info(
            "文件监视：.wps 实验支持=%s", "开启" if enabled else "关闭"
        )
        try:
            self.config.save()
        except OSError as exc:
            self.logger.exception("保存 .wps 实验开关失败")
            self._set_status(
                f".wps 开关已临时生效，但配置写入失败：{exc}", "warning"
            )
        # config.validate() 在关闭实验支持时可能清空 .wps 路径。
        self.set_docx_watch_path_var.set(self.config.doc_watch_path)
        if self.config.doc_watch_enabled:
            self._apply_docx_watch_runtime(
                self.config.doc_watch_enabled,
                path=self.config.doc_watch_path,
            )
        self._sync_wps_backup_runtime()

    def _sync_wps_backup_runtime(self, target_path: str = "") -> None:
        """按“主文件监视已运行 + 实验开关打开”决定是否启动备份监听。"""
        target = (target_path or self.config.doc_watch_path).strip()
        main_active = (
            self.docx_watch_monitor is not None
            and self.docx_watch_monitor.is_running
        )
        if not (
            self.config.doc_watch_enabled
            and self.config.wps_backup_enabled
            and main_active
            and target
            and not self._closing
        ):
            self._stop_wps_backup_watcher()
            if not self.config.wps_backup_enabled:
                self._update_wps_backup_detail("WPS 备份：未启用")
            elif not self.config.doc_watch_enabled:
                self._update_wps_backup_detail("WPS 备份：需先启用文件监视")
            elif not target:
                self._update_wps_backup_detail("WPS 备份：需先选择文件监视目标")
            return

        resolved = self._resolve_docx_watch_path(target)
        if (
            self.wps_backup_watcher is not None
            and self.wps_backup_watcher.is_running
            and self.wps_backup_watcher.current_target == resolved
        ):
            return
        self._stop_wps_backup_watcher()
        self._start_wps_backup_watcher(resolved)

    def _start_wps_backup_watcher(self, target_path: str) -> None:
        if self._closing or not self.config.wps_backup_enabled:
            return
        self._wps_backup_session += 1
        session = self._wps_backup_session
        self._wps_backup_last_time = ""
        watcher = WpsBackupWatcher(
            poll_interval_ms=5000,
            allow_wps=self.config.wps_native_enabled,
            on_snapshot=lambda snapshot: self._result_queue.put(
                ("wps_backup_snapshot", (session, snapshot))
            ),
            logger=self.logger,
        )
        if not watcher.set_target(target_path):
            self._update_wps_backup_detail("WPS 备份：目标文件不支持")
            return
        self.wps_backup_watcher = watcher
        if not watcher.start():
            self.wps_backup_watcher = None
            self._update_wps_backup_detail("WPS 备份：启动失败")
            return
        self._update_wps_backup_detail(
            "WPS 备份：已启用，等待新草稿（间隔不固定）"
        )
        self.logger.info("WPS 备份快照监听已启用：%s", target_path)

    def _stop_wps_backup_watcher(self, *, clear_status: bool = True) -> None:
        self._wps_backup_session += 1
        watcher = self.wps_backup_watcher
        self.wps_backup_watcher = None
        if watcher is not None:
            try:
                watcher.stop()
            except Exception:
                self.logger.exception("停止 WPS 备份监听失败")
        if clear_status:
            self._wps_backup_last_time = ""
            try:
                self.wps_backup_status_var.set("")
                self.wps_backup_status_label.configure(style="Muted.TLabel")
            except (tk.TclError, AttributeError):
                pass
            self._update_wps_backup_detail("WPS 备份：未启用")

    def _update_wps_backup_detail(self, text: str) -> None:
        if hasattr(self, "wps_backup_detail_var"):
            try:
                self.wps_backup_detail_var.set(text)
            except tk.TclError:
                pass

    def _clear_wps_backup_status(self) -> None:
        """磁盘上的已保存 docx 成为权威内容后，清除“草稿”标记。"""
        self._wps_backup_last_time = ""
        self._wps_backup_last_ts = 0.0
        try:
            self.wps_backup_status_var.set("")
            self.wps_backup_status_label.configure(style="Muted.TLabel")
        except (tk.TclError, AttributeError):
            pass
        if not self.config.wps_backup_enabled:
            self._update_wps_backup_detail("WPS 备份：未启用")
        elif self.wps_backup_watcher is not None:
            self._update_wps_backup_detail("WPS 备份：已启用，等待新草稿")

    @staticmethod
    def _format_wps_draft_time(snapshot: WpsBackupSnapshot) -> str:
        try:
            return datetime.strptime(
                snapshot.stamp[:14], "%Y%m%d%H%M%S"
            ).strftime("%H:%M")
        except (TypeError, ValueError):
            try:
                return datetime.fromtimestamp(snapshot.mtime).strftime("%H:%M")
            except (OSError, ValueError):
                return "未知"

    def _handle_wps_backup_snapshot(
        self, session: int, snapshot: WpsBackupSnapshot
    ) -> None:
        """把 WPS 草稿镜像到编辑区；不立即保存为正式稿。

        草稿只在前述“主文件监视已运行且实验开关打开”时才会到达这里。
        失败静默是模块层的职责；GUI 只做状态提示。
        """
        if session != self._wps_backup_session or self._closing:
            return
        if not (self.config.doc_watch_enabled and self.config.wps_backup_enabled):
            return
        if self._word_sync_is_locked():
            self.logger.info(
                "Word 同步已锁定，忽略 WPS 草稿：%s", snapshot.document_name
            )
            return

        # 安全阀：草稿必须比磁盘上最后保存的 docx 更新，避免旧草稿覆盖新文件。
        target_mtime = 0.0
        try:
            target_mtime = os.stat(self.config.doc_watch_path).st_mtime
        except OSError:
            target_mtime = 0.0
        if target_mtime and snapshot.captured_timestamp < target_mtime:
            self.logger.info(
                "WPS 草稿早于磁盘文件，已忽略：%s（草稿 %s）",
                snapshot.document_name,
                snapshot.captured_at,
            )
            self._update_wps_backup_detail(
                "WPS 备份：忽略旧草稿 "
                f"{self._format_wps_draft_time(snapshot)}"
            )
            return

        incoming = snapshot.text
        current = self._get_editor_text()
        if current == incoming:
            return

        # 草稿覆盖前，先给当前编辑区留版本退路。
        if current.strip() and current != self.last_saved_text:
            self._save_now(
                source="wps_backup_before",
                note="WPS 草稿覆盖前快照",
                previous_text=self.last_saved_text,
                quiet=True,
                document_name=self._document_name,
            )

        self._mirror_word_text(incoming)
        if snapshot.document_name:
            self._document_name = self._clean_document_name(
                snapshot.document_name
            )
        self._wps_backup_last_time = snapshot.captured_at
        self._wps_backup_last_ts = snapshot.captured_timestamp
        draft_time = self._format_wps_draft_time(snapshot)
        try:
            self.wps_backup_status_var.set(f"草稿：{draft_time}")
            self.wps_backup_status_label.configure(style="Warning.TLabel")
        except (tk.TclError, AttributeError):
            pass
        self._update_wps_backup_detail(
            f"WPS 备份：已载入草稿 {draft_time}"
            f"（{snapshot.document_name}）"
        )
        self._set_status(
            f"已载入 WPS 草稿（{draft_time}）。源文件尚未保存，"
            "请核对后在 WPS 中 Ctrl+S。",
            "warning",
        )

    def _import_file(self) -> None:
        path = filedialog.askopenfilename(
            parent=self.root,
            title="导入论文文件",
            filetypes=[
                ("支持的文档", "*.docx *.txt *.md *.markdown *.json"),
                ("Word 文档", "*.docx"),
                ("文本文件", "*.txt *.md *.markdown"),
                ("JSON 文件", "*.json"),
                ("所有文件", "*.*"),
            ],
        )
        if not path:
            return
        try:
            text = self.storage.import_text_file(path)
        except (StorageError, DocxDependencyError) as exc:
            messagebox.showerror("导入失败", str(exc), parent=self.root)
            self.logger.error("导入文件失败：%s", exc)
            return
        except Exception as exc:
            messagebox.showerror("导入失败", f"读取文件时出错：{exc}", parent=self.root)
            self.logger.exception("导入文件异常")
            return
        if not text.strip():
            messagebox.showinfo("导入提示", "文件中没有可导入的文本。", parent=self.root)
            return
        self.logger.info("文件导入：%s（%d 字符）", path, len(text))
        self._import_external_text(
            text,
            origin=f"文件 {Path(path).name}",
            source="import",
            document_name=Path(path).name,
        )

    def _import_external_text(
        self,
        text: str,
        *,
        origin: str,
        source: str,
        document_name: str = "",
    ) -> None:
        """把 Word/文件读取结果导入编辑区，由用户选择替换或追加。"""
        if self._import_guard:
            return
        text = text.strip("\n")
        if not text.strip():
            messagebox.showinfo("导入提示", "没有可导入的文本。", parent=self.root)
            return
        current = self._get_editor_text()
        if current.strip():
            choice = messagebox.askyesnocancel(
                origin,
                f"读取到 {format_size(len(text))} 文本。\n\n"
                "是：替换当前全文\n否：追加到文末\n取消：不导入",
                parent=self.root,
            )
            if choice is None:
                self._set_status("已取消导入。", "info")
                return
            replace = bool(choice)
        else:
            replace = True

        self._import_guard = True
        try:
            if replace and current and current != self.last_saved_text:
                if not self._save_now(
                    source=f"{source}_before",
                    note=f"{origin} 替换前快照",
                    previous_text=self.last_saved_text,
                ):
                    if not messagebox.askyesno(
                        "保存失败",
                        "当前稿保存失败，仍要继续替换吗？",
                        parent=self.root,
                    ):
                        return
            if replace:
                self._set_editor_text(text)
                if document_name:
                    self._document_name = self._clean_document_name(
                        document_name
                    )
                self.dirty = True
                self.logger.info("%s：替换全文 %d 字符", origin, len(text))
                saved = self._save_now(
                    source=source,
                    note=f"{origin}：替换全文",
                    previous_text=self.last_saved_text,
                )
                if saved:
                    self._set_status(f"{origin} 已替换全文并保存。", "success")
                else:
                    self._set_status(
                        f"{origin} 已替换全文，但保存失败，请手动保存。", "danger"
                    )
            else:
                self._suppress_modified = True
                try:
                    self.editor.edit_separator()
                    prefix = "\n\n" if not current.endswith("\n") else (
                        "\n" if current.endswith("\n") and not current.endswith("\n\n") else ""
                    )
                    self.editor.insert(tk.END, prefix + text)
                    self.editor.edit_separator()
                    self.editor.edit_modified(False)
                finally:
                    self._suppress_modified = False
                self.dirty = True
                self.editor.see(tk.END)
                self._update_counts()
                self._refresh_sections()
                self.logger.info("%s：追加 %d 字符", origin, len(text))
                saved = self._save_now(
                    source=source,
                    note=f"{origin}：追加",
                    previous_text=self.last_saved_text,
                )
                if saved:
                    self._set_status(f"{origin} 已追加并保存。", "success")
                else:
                    self._set_status(
                        f"{origin} 已追加，但保存失败，请手动保存。", "danger"
                    )
        except Exception:
            self.logger.exception("导入外部文本失败")
            self._set_status("导入失败，详见日志。", "danger")
            messagebox.showerror("导入失败", "处理导入文本时出错，详见日志。", parent=self.root)
        finally:
            self._import_guard = False

    def _export_copy(self) -> None:
        suggested = self.storage.suggested_export_name("docx")
        target = filedialog.asksaveasfilename(
            parent=self.root,
            title="导出明文副本",
            initialdir=str(self.storage.data_dir),
            initialfile=suggested,
            defaultextension=".docx",
            filetypes=[
                ("Word 文档", "*.docx"),
                ("纯文本", "*.txt"),
                ("JSON", "*.json"),
            ],
        )
        if not target:
            return
        suffix = Path(target).suffix.lower().lstrip(".")
        if suffix not in {"txt", "docx", "json"}:
            messagebox.showerror(
                "导出失败", "请使用 .txt、.docx 或 .json 扩展名。", parent=self.root
            )
            return
        try:
            result = self.storage.export_copy(target, self._get_editor_text(), suffix)
        except DocxDependencyError as exc:
            messagebox.showerror("导出失败", str(exc), parent=self.root)
            return
        except StorageError as exc:
            messagebox.showerror("导出失败", str(exc), parent=self.root)
            self.logger.error("导出失败：%s", exc)
            return
        except Exception as exc:
            messagebox.showerror("导出失败", f"导出时出错：{exc}", parent=self.root)
            self.logger.exception("导出异常")
            return
        security_note = (
            "\n\n注意：这是明文文件，请妥善保管。"
            if self.cipher.enabled
            else ""
        )
        messagebox.showinfo(
            "导出完成",
            f"已导出到：\n{result}{security_note}",
            parent=self.root,
        )
        self._set_status(f"已导出明文副本：{result}", "success")

    def _browse_data_dir(self) -> None:
        selected = filedialog.askdirectory(
            parent=self.root,
            title="选择数据保存目录",
            initialdir=self.config.resolved_data_dir
            if self.config.resolved_data_dir.exists()
            else str(Path.home()),
        )
        if selected:
            self.set_data_dir_var.set(selected)

    # ==================================================================
    # AI
    # ==================================================================
    def _run_ai(self) -> None:
        if self.ai_running:
            return
        action = self.action_var.get()
        extra = self.extra_var.get().strip()

        try:
            ranges = self.editor.tag_ranges("sel")
        except tk.TclError:
            ranges = ()
        if ranges and len(ranges) >= 2:
            start_index = str(ranges[0])
            end_index = str(ranges[1])
            source_text = self.editor.get(start_index, end_index)
            try:
                line_no = int(str(start_index).split(".")[0])
                section = section_at_line(self._sections, line_no).category
            except (ValueError, IndexError):
                section = "其他"
            context = AIContext(
                start_index=start_index,
                end_index=end_index,
                source_text=source_text,
                section=section,
            )
        else:
            source_text = self._get_editor_text()
            source_text = source_text.strip()
            try:
                line_no = int(self.editor.index("insert").split(".")[0])
                section = section_at_line(self._sections, line_no).category
            except (ValueError, IndexError, tk.TclError):
                section = "其他"
            context = AIContext(
                start_index=None,
                end_index=None,
                source_text=source_text,
                section=section,
            )

        if not source_text.strip():
            messagebox.showwarning(
                "没有文本", "请先输入或选中一段论文文本。", parent=self.root
            )
            return
        if len(source_text) > self.config.max_input_chars:
            messagebox.showwarning(
                "文本过长",
                f"选中文本 {len(source_text)} 字符，超过限制 "
                f"{self.config.max_input_chars}。请选中较短片段，"
                "或在 config.ini 中调整 max_input_chars。",
                parent=self.root,
            )
            return

        self.ai_context = context
        self.last_ai_result = None
        self._set_ai_action_buttons(False)
        self._set_ai_output("正在调用模型，请稍候…")
        self.ai_running = True
        self.ai_run_button.state(["disabled"])
        self.ai_progress.start(12)
        self.ai_status_var.set("请求中…")
        self._set_status(
            f"正在执行 AI：{action}（{format_size(len(source_text))}）…", "info"
        )

        client = self.ai_client

        def worker() -> None:
            try:
                result = client.process(
                    action,
                    source_text,
                    section=section,
                    extra_instruction=extra,
                )
                self._result_queue.put(("ai_ok", result))
            except AIError as exc:
                self._result_queue.put(("ai_error", str(exc)))
            except Exception as exc:
                self._result_queue.put(("ai_error", f"AI 调用失败：{exc}"))

        threading.Thread(target=worker, name="ai-worker", daemon=True).start()

    def _finish_ai_ok(self, result: AIResult) -> None:
        self.ai_running = False
        self.ai_run_button.state(["!disabled"])
        self.ai_progress.stop()
        self.ai_status_var.set(f"已返回 · {result.elapsed_seconds:.1f}s")
        self.ai_run_button.configure(text="重新生成")
        self.last_ai_result = result
        self._set_ai_output(result.text)
        self._set_ai_action_buttons(True)
        # 没有选区时只能插入到光标处，避免误把全文替换掉。
        if self.ai_context is None or self.ai_context.start_index is None:
            self.ai_replace_button.state(["disabled"])
        else:
            self.ai_replace_button.state(["!disabled"])
        if result.truncated:
            self._set_status(
                "AI 输出达到 max_tokens 上限，可能被截断，请提高 max_tokens 或缩短输入。",
                "warning",
            )
            messagebox.showwarning(
                "输出可能被截断",
                "模型输出达到 max_tokens 上限。建议提高 max_tokens、"
                "缩短输入，或只处理选中的段落。",
                parent=self.root,
            )
        else:
            self._set_status(
                f"AI 完成：{result.action}，{format_size(result.output_chars)}，"
                f"用时 {result.elapsed_seconds:.1f}s。",
                "success",
            )
        self.logger.info("AI 结果已返回：%s", result.action)

    def _finish_ai_error(self, message: str) -> None:
        self.ai_running = False
        self.ai_run_button.state(["!disabled"])
        self.ai_progress.stop()
        self.ai_status_var.set("请求失败")
        self.ai_run_button.configure(text="生成结果")
        self.last_ai_result = None
        self._set_ai_output(f"调用失败：\n{message}")
        self._set_ai_action_buttons(False)
        self._set_status("AI 调用失败：" + message, "danger")
        messagebox.showerror("AI 调用失败", message, parent=self.root)

    def _get_ai_output(self) -> str:
        return self.ai_output.get("1.0", "end-1c")

    def _set_ai_output(self, text: str) -> None:
        self.ai_output.delete("1.0", tk.END)
        if text:
            self.ai_output.insert("1.0", text)
        self.ai_output.edit_modified(True)
        self._on_ai_output_modified()

    def _set_ai_action_buttons(self, enabled: bool) -> None:
        for widget in (
            self.ai_replace_button,
            self.ai_insert_button,
            self.ai_copy_button,
        ):
            if enabled:
                widget.state(["!disabled"])
            else:
                widget.state(["disabled"])

    def _apply_ai_replace(self) -> None:
        result_text = self._get_ai_output().strip()
        if not result_text:
            return
        context = self.ai_context
        if context is None or context.start_index is None or context.end_index is None:
            messagebox.showinfo(
                "没有选区",
                "发起 AI 时没有选中文本，请使用“插入光标处”，或者重新选中文本再执行。",
                parent=self.root,
            )
            return
        try:
            current_selected = self.editor.get(context.start_index, context.end_index)
        except tk.TclError:
            messagebox.showerror(
                "无法替换", "原选区已失效，请重新选中文本后应用。", parent=self.root
            )
            return
        if current_selected != context.source_text:
            if not messagebox.askyesno(
                "原文已变化",
                "发起 AI 后，选中的原文发生了修改。仍要替换该范围吗？",
                parent=self.root,
            ):
                return
        self._suppress_modified = True
        try:
            self.editor.edit_separator()
            self.editor.delete(context.start_index, context.end_index)
            self.editor.insert(context.start_index, result_text)
            self.editor.edit_separator()
            self.editor.edit_modified(False)
            self.editor.mark_set("insert", context.start_index)
            self.editor.see(context.start_index)
        except tk.TclError as exc:
            messagebox.showerror("应用失败", f"无法写入编辑区：{exc}", parent=self.root)
            return
        finally:
            self._suppress_modified = False
        self._after_ai_applied("替换选中内容")

    def _apply_ai_insert(self) -> None:
        result_text = self._get_ai_output().strip()
        if not result_text:
            return
        self._suppress_modified = True
        try:
            insert_at = self.editor.index("insert")
            self.editor.edit_separator()
            self.editor.insert(insert_at, result_text)
            self.editor.edit_separator()
            self.editor.edit_modified(False)
            self.editor.mark_set("insert", f"{insert_at}+{len(result_text)}c")
            self.editor.see("insert")
        except tk.TclError as exc:
            messagebox.showerror("应用失败", f"无法写入编辑区：{exc}", parent=self.root)
            return
        finally:
            self._suppress_modified = False
        self._after_ai_applied("插入 AI 内容")

    def _after_ai_applied(self, action_label: str) -> None:
        self.dirty = True
        self._update_counts()
        self._refresh_sections()
        self._update_ai_scope()
        self.editor.focus_set()
        # 同一份结果已经写入后，禁用“替换选中内容”，避免重复点击把新内容
        # 又覆盖一次；如需再次使用，可重新选中原文并发起 AI。
        self.ai_context = None
        self.ai_replace_button.state(["disabled"])
        self.logger.info("应用 AI 内容：%s", action_label)
        saved = self._save_now(
            source="ai",
            note=f"AI 应用：{action_label}",
            previous_text=self.last_saved_text,
        )
        if saved:
            self._set_status(f"{action_label}并已保存。", "success")
        else:
            self._set_status(
                f"{action_label}，但自动保存失败，请手动保存。", "danger"
            )

    def _copy_ai_result(self) -> None:
        text = self._get_ai_output().strip()
        if not text:
            return
        try:
            self.root.clipboard_clear()
            self.root.clipboard_append(text)
            self.root.update_idletasks()
            if hasattr(self, "clipboard_monitor"):
                self.clipboard_monitor.mark_processed(text)
            self._set_status("AI 结果已复制到剪贴板。", "success")
        except tk.TclError as exc:
            messagebox.showerror("复制失败", str(exc), parent=self.root)

    def _clear_ai_output(self) -> None:
        self._set_ai_output("")
        self.last_ai_result = None
        self._set_ai_action_buttons(False)
        self.ai_status_var.set("Ctrl+Enter 生成")
        self.ai_run_button.configure(text="生成结果")
        self.ai_context = None

    # ==================================================================
    # 版本历史
    # ==================================================================
    def _refresh_versions(self, select_id: str | None = None) -> None:
        """重建版本树，并尽量保留用户当前的多选和焦点。

        自动保存间隔缩短到 5/10 秒后，刷新会变得频繁；不能每刷新一次就
        把用户正在准备删除的多选重置成单行。
        """
        if self._preview_after_id is not None:
            try:
                self.root.after_cancel(self._preview_after_id)
            except tk.TclError:
                pass
            self._preview_after_id = None

        previous_selection = tuple(self.version_tree.selection())
        previous_focus = self.version_tree.focus()

        try:
            records = self.versions.list_versions()
        except Exception as exc:
            self.logger.exception("读取版本列表失败")
            self._set_status(f"读取版本列表失败：{exc}", "danger")
            return

        for item in self.version_tree.get_children():
            self.version_tree.delete(item)

        for record in records:
            note = record.note.replace("\n", " ")[:40]
            is_current = record.version_id == self.current_version_id
            self.version_tree.insert(
                "",
                tk.END,
                iid=record.version_id,
                values=(
                    "当前" if is_current else "",
                    self._format_version_time(record.created_at),
                    _SOURCE_LABELS.get(record.source, record.source),
                    self._display_document_name(record.document_name),
                    record.char_count,
                    note,
                ),
            )

        if records:
            restored = [
                version_id
                for version_id in previous_selection
                if self.version_tree.exists(version_id)
            ]
            if restored:
                targets = restored
                focus = (
                    previous_focus
                    if previous_focus and previous_focus in restored
                    else restored[0]
                )
            else:
                target = (
                    select_id
                    if select_id and self.version_tree.exists(select_id)
                    else ""
                )
                if not target:
                    # 优先选中“当前版本”，否则选中最新版本。
                    if self.current_version_id and self.version_tree.exists(
                        self.current_version_id
                    ):
                        target = self.current_version_id
                    else:
                        target = records[0].version_id
                targets = [target]
                focus = target

            self.version_tree.selection_set(*targets)
            self.version_tree.focus(focus)
            self.version_tree.see(focus)
            preview_target = (
                focus
                if focus in self.version_tree.selection()
                else self.version_tree.selection()[0]
            )
            self._preview_version(preview_target)
        else:
            self.version_preview_title_var.set("版本预览（暂无版本）")
            self._set_version_preview("暂时没有历史版本。第一次保存后会自动生成。")
        self._update_version_action_states()

    def _update_version_action_states(self) -> None:
        """按版本数量和选区启用/禁用删除相关按钮。"""
        if not hasattr(self, "version_delete_button"):
            return
        has_versions = bool(self.version_tree.get_children())
        selection = self.version_tree.selection()
        has_selection = bool(selection)
        for button, enabled in (
            (self.version_delete_button, has_versions and has_selection),
            (self.version_select_all_button, has_versions),
            (self.version_clear_all_button, has_versions),
            (
                getattr(self, "version_compare_button", None),
                has_versions and len(selection) == 1,
            ),
        ):
            if button is None:
                continue
            try:
                button.state(["!disabled"] if enabled else ["disabled"])
            except tk.TclError:
                pass

    def _update_version_menu_states(self) -> None:
        selection = self.version_tree.selection()
        compare_state = tk.NORMAL if len(selection) == 1 else tk.DISABLED
        action_state = tk.NORMAL if selection else tk.DISABLED
        self.version_compare_submenu.entryconfigure(0, state=compare_state)
        self.version_menu.entryconfigure(1, state=compare_state)
        self.version_menu.entryconfigure(3, state=action_state)

    def _show_version_menu(self, event: tk.Event) -> str:
        row = self.version_tree.identify_row(event.y)
        if not row:
            return "break"
        if row not in self.version_tree.selection():
            self.version_tree.selection_set(row)
        self.version_tree.focus(row)
        self._update_version_action_states()
        self._update_version_menu_states()
        try:
            self.version_menu.tk_popup(event.x_root, event.y_root)
        finally:
            self.version_menu.grab_release()
        return "break"

    def _select_all_versions_event(self, _event: tk.Event | None = None) -> str:
        self._select_all_versions()
        return "break"

    def _select_all_versions(self) -> None:
        children = self.version_tree.get_children()
        if not children:
            return
        self.version_tree.selection_set(*children)
        self.version_tree.focus(children[0])
        self.version_tree.see(children[0])
        self._preview_version(children[0])
        self._update_version_action_states()

    def _reconcile_current_version_id(self, text: str | None = None) -> None:
        """确保 current_version_id 仍对应一个现存版本。

        删除版本或从旧 current.json 启动时，记录中的版本号可能已经不存在。
        此时用当前正文的哈希在剩余版本中寻找最新同内容记录；找不到就清空。
        """
        try:
            records = self.versions.list_versions()
        except Exception:
            self.current_version_id = ""
            return
        existing_ids = {record.version_id for record in records}
        if self.current_version_id and self.current_version_id in existing_ids:
            return

        content = self._get_editor_text() if text is None else text
        content_hash = sha256_text(normalize_newlines(content))
        match = next(
            (record for record in records if record.sha256 == content_hash),
            None,
        )
        self.current_version_id = match.version_id if match else ""

    def _confirm_and_delete_versions(
        self,
        records: list[VersionRecord],
        *,
        clear_all: bool,
    ) -> None:
        """确认并执行版本删除（单条、多选或全部）。"""
        if not records:
            messagebox.showinfo(
                "删除版本", "没有可删除的历史版本。", parent=self.root
            )
            return

        ids = [record.version_id for record in records]
        total_versions = self.versions.count
        includes_current = bool(
            self.current_version_id and self.current_version_id in ids
        )
        all_versions = len(set(ids)) >= total_versions

        if clear_all or all_versions:
            title = "清空全部历史版本"
            body = (
                f"将删除全部 {len(ids)} 个历史版本快照，删除后不可撤销。\n\n"
                "当前编辑区、current.txt/json/docx 和时间戳 backups 不会被删除。\n"
                "清空后，后续编辑、自动保存或 Word 后台同步仍可能生成新版本。"
            )
        elif len(records) == 1:
            record = records[0]
            source = _SOURCE_LABELS.get(record.source, record.source)
            note = record.note.replace("\n", " ")[:60]
            title = "删除历史版本"
            body = (
                f"将删除以下版本，删除后不可撤销：\n\n"
                f"时间：{self._format_version_time(record.created_at)}\n"
                f"来源：{source}\n"
                f"来源文档：{record.document_name or '—'}\n"
                f"字数：{record.char_count}\n"
                f"说明：{note or '无'}\n\n"
                "当前编辑区、current.* 和 backups 不会被删除。"
            )
        else:
            title = "删除选中的历史版本"
            body = (
                f"将删除选中的 {len(records)} 个历史版本，删除后不可撤销。\n\n"
                "当前编辑区、current.* 和 backups 不会被删除。"
            )

        if includes_current:
            body += (
                "\n\n注意：选中范围包含当前版本（★）。当前稿内容仍会保留，"
                "但该版本标记会被清除或重新匹配到剩余的同内容版本。"
            )

        if not messagebox.askyesno(
            title,
            body + "\n\n确定继续吗？",
            parent=self.root,
            icon=messagebox.WARNING,
            default=messagebox.NO,
        ):
            return

        try:
            if clear_all:
                result = self.versions.delete_all_versions()
            else:
                result = self.versions.delete_versions(ids)
        except VersionError as exc:
            # 快照可能已删除但索引写失败；先让界面与内存保持一致，再提示错误。
            self._reconcile_current_version_id()
            self._refresh_versions()
            messagebox.showerror("删除版本失败", str(exc), parent=self.root)
            self.logger.exception("删除历史版本失败")
            return
        except Exception as exc:
            self.logger.exception("删除历史版本出现异常")
            self._reconcile_current_version_id()
            self._refresh_versions()
            messagebox.showerror(
                "删除版本失败", f"删除历史版本时出错：{exc}", parent=self.root
            )
            return

        self._reconcile_current_version_id()
        self._refresh_versions()
        self.logger.info(
            "手动删除历史版本：成功 %d 个，失败 %d 个",
            result.deleted_count,
            len(result.failed_ids),
        )
        self._set_status(
            f"已删除 {result.deleted_count} 个历史版本；当前稿和 backups 未受影响。",
            "warning" if result.failed_ids else "success",
        )
        if result.failed_ids:
            messagebox.showwarning(
                "部分版本未删除",
                f"有 {len(result.failed_ids)} 个版本文件无法删除，已保留在版本列表中。\n"
                "请关闭可能占用文件的程序后重试。",
                parent=self.root,
            )

    def _delete_selected_versions(self) -> None:
        selection = list(self.version_tree.selection())
        if not selection:
            messagebox.showinfo(
                "删除版本", "请先选择要删除的历史版本。", parent=self.root
            )
            return
        records_by_id = {
            record.version_id: record for record in self.versions.list_versions()
        }
        records = [
            records_by_id[version_id]
            for version_id in selection
            if version_id in records_by_id
        ]
        self._confirm_and_delete_versions(records, clear_all=False)

    def _clear_all_versions(self) -> None:
        records = self.versions.list_versions()
        if not records:
            messagebox.showinfo(
                "清空版本", "当前没有历史版本。", parent=self.root
            )
            return
        self._confirm_and_delete_versions(records, clear_all=True)

    @staticmethod
    def _clean_document_name(value: object) -> str:
        """统一来源文档名：去空白并限制长度。"""
        return str(value or "").strip()[:200]

    @staticmethod
    def _display_document_name(value: str, max_chars: int = 12) -> str:
        """显示文档名；空值显示 —，过长时中间省略并保留扩展名。"""
        name = str(value or "").strip()
        if not name:
            return "—"
        if len(name) <= max_chars:
            return name
        suffix = Path(name).suffix
        if not suffix or len(suffix) > 10:
            suffix = ""
        stem = name[: len(name) - len(suffix)] if suffix else name
        keep = max(4, max_chars - len(suffix) - 1)
        head = max(1, keep // 2)
        tail = max(0, keep - head)
        elided = stem[:head] + "…" + (stem[-tail:] if tail else "")
        return elided + suffix

    @staticmethod
    def _format_version_time(created_at: str) -> str:
        try:
            dt = datetime.fromisoformat(created_at)
            return dt.strftime("%Y-%m-%d %H:%M:%S")
        except (ValueError, TypeError):
            return (created_at or "").replace("T", " ")[:19]

    def _on_version_select(self, _event: tk.Event | None = None) -> None:
        self._update_version_action_states()
        if self._preview_after_id is not None:
            try:
                self.root.after_cancel(self._preview_after_id)
            except tk.TclError:
                pass
        self._preview_after_id = self.root.after(120, self._preview_selection_now)

    def _preview_selection_now(self) -> None:
        self._preview_after_id = None
        selection = self.version_tree.selection()
        if not selection:
            return
        focus = self.version_tree.focus()
        target = focus if focus in selection else selection[0]
        self._preview_version(target)

    def _preview_version(self, version_id: str) -> None:
        try:
            snapshot = self.versions.get_version(version_id)
        except VersionError as exc:
            self.version_preview_title_var.set("版本预览（读取失败）")
            self._set_version_preview(str(exc))
            return
        document_part = ""
        if snapshot.record.document_name:
            document_part = (
                f" · 来源：{self._display_document_name(snapshot.record.document_name, 48)}"
            )
        title = (
            f"预览：{self._format_version_time(snapshot.record.created_at)}"
            f"{document_part} · {format_size(len(snapshot.text))}"
        )
        self.version_preview_title_var.set(title)
        detail = snapshot.record.document_name or "未记录来源文档"
        note = snapshot.record.note or "无版本说明"
        self.version_preview_title_var.set(
            f"{self._format_version_time(snapshot.record.created_at)} · {format_size(len(snapshot.text))}\n"
            f"来源：{detail}\n{note[:160]}"
        )
        text = snapshot.text
        if len(text) > _PREVIEW_LIMIT:
            text = (
                text[:_PREVIEW_LIMIT]
                + f"\n\n……（预览仅显示前 {_PREVIEW_LIMIT} 字符，"
                "回退时会恢复完整版本）"
            )
        self._set_version_preview(text or "（该版本为空）")

    def _set_version_preview(self, text: str) -> None:
        self.version_preview.configure(state=tk.NORMAL)
        self.version_preview.delete("1.0", tk.END)
        self.version_preview.insert("1.0", text)
        self.version_preview.configure(state=tk.DISABLED)

    def _compare_selected_version(self, version_id: str | None = None) -> None:
        """并排对比当前编辑区与所选历史版本。"""
        if version_id is None:
            selection = self.version_tree.selection()
            if len(selection) != 1:
                messagebox.showinfo(
                    "版本对比",
                    "请只选择一个历史版本进行对比。",
                    parent=self.root,
                )
                return
            version_id = selection[0]
        window = self.version_compare_window
        if window is not None and window.exists():
            window.show_version(version_id)
        else:
            self.version_compare_window = VersionCompareWindow(self, version_id)

    def _rollback_selected(self) -> None:
        selection = self.version_tree.selection()
        if not selection:
            messagebox.showinfo("回退版本", "请先在列表中选择一个版本。", parent=self.root)
            return
        if len(selection) != 1:
            messagebox.showinfo(
                "回退版本", "回退请只选择一个版本。", parent=self.root
            )
            return
        self._rollback_to_version(selection[0])

    def _rollback_previous(self) -> None:
        records = self.versions.list_versions()
        if not records:
            messagebox.showinfo("回退版本", "还没有历史版本。", parent=self.root)
            return
        target: VersionRecord | None = None
        current_id = self.current_version_id
        if current_id:
            for index, record in enumerate(records):
                if record.version_id == current_id and index + 1 < len(records):
                    target = records[index + 1]
                    break
        if target is None and len(records) >= 2:
            target = records[1]
        if target is None:
            messagebox.showinfo(
                "回退版本", "没有更早的版本可以回退。", parent=self.root
            )
            return
        self._rollback_to_version(target.version_id)

    def _rollback_to_version(self, version_id: str) -> None:
        try:
            snapshot: VersionSnapshot = self.versions.get_version(version_id)
        except VersionError as exc:
            messagebox.showerror("回退失败", str(exc), parent=self.root)
            return

        if snapshot.text == self._get_editor_text():
            messagebox.showinfo(
                "无需回退", "当前编辑区内容与该版本完全一致。", parent=self.root
            )
            return
        if not messagebox.askyesno(
            "确认回退",
            f"回退到 {self._format_version_time(snapshot.record.created_at)} "
            f"的版本（{format_size(len(snapshot.text))}）？\n"
            f"来源文档：{snapshot.record.document_name or '未记录'}\n\n"
            "当前内容会先保存，并生成一个可再次回退的新版本。",
            parent=self.root,
        ):
            return

        if self._get_editor_text() != self.last_saved_text:
            if not self._save_now(
                source="rollback_before",
                note="回退前自动快照",
                previous_text=self.last_saved_text,
            ):
                if not messagebox.askyesno(
                    "保存失败",
                    "当前内容保存失败。仍要继续回退吗？",
                    parent=self.root,
                ):
                    return

        self._set_editor_text(snapshot.text)
        if snapshot.record.document_name:
            self._document_name = self._clean_document_name(
                snapshot.record.document_name
            )
        self.dirty = True
        self.logger.info("回退到版本：%s", version_id)
        ok = self._save_now(
            source="rollback",
            note=f"回退到版本 {version_id}",
            force=True,
            previous_text=self.last_saved_text,
        )
        if ok:
            self._set_status(f"已回退到版本 {version_id}，并生成新版本。", "success")
        else:
            self._set_status("已载入历史版本，但自动保存失败，请手动保存。", "danger")

    # ==================================================================
    # 设置
    # ==================================================================
    def _save_settings(self) -> None:
        try:
            interval = int(self.set_interval_var.get())
            max_versions = int(self.set_max_versions_var.get())
            max_tokens = int(self.set_max_tokens_var.get())
            timeout = int(self.set_timeout_var.get())
            temperature = float(self.set_temperature_var.get())
            word_sync_seconds = int(self.set_word_sync_interval_var.get())
            docx_watch_interval_ms = int(
                self.set_docx_watch_interval_var.get()
            )
            docx_watch_stale_minutes = int(
                self.set_docx_watch_stale_var.get()
            )
        except ValueError:
            messagebox.showerror(
                "设置无效",
                "自动保存间隔、最大版本数、max_tokens、超时时间、"
                "Word 轮询间隔、文件监视间隔和超时提醒必须为整数，"
                "temperature 必须为数字。",
                parent=self.root,
            )
            return
        if not 1 <= word_sync_seconds <= 10:
            messagebox.showerror(
                "设置无效", "Word 轮询间隔请设置为 1~10 秒。", parent=self.root
            )
            return
        if not 500 <= docx_watch_interval_ms <= 10000:
            messagebox.showerror(
                "设置无效",
                "文件监视轮询间隔请设置为 500~10000 毫秒。",
                parent=self.root,
            )
            return
        if not 1 <= docx_watch_stale_minutes <= 1440:
            messagebox.showerror(
                "设置无效",
                "文件监视超时提醒请设置为 1~1440 分钟。",
                parent=self.root,
            )
            return

        docx_watch_path = self.set_docx_watch_path_var.get().strip()
        if self.set_docx_watch_enabled_var.get() and not docx_watch_path:
            messagebox.showerror(
                "设置无效",
                "已启用文件监视，但还没有选择 .docx 文件。",
                parent=self.root,
            )
            return
        if docx_watch_path:
            docx_watch_path = self._resolve_docx_watch_path(docx_watch_path)
            error = validate_docx_watch_path(
                docx_watch_path,
                forbidden_dir=self.storage.data_dir,
                allow_wps=self.set_wps_native_enabled_var.get(),
            )
            if error:
                messagebox.showerror("设置无效", error, parent=self.root)
                return
        if not AUTOSAVE_INTERVAL_MIN <= interval <= AUTOSAVE_INTERVAL_MAX:
            messagebox.showerror(
                "设置无效",
                f"自动保存间隔请设置为 {AUTOSAVE_INTERVAL_MIN}~"
                f"{AUTOSAVE_INTERVAL_MAX} 秒；可点 5 秒或 10 秒快捷按钮，"
                "也可使用工具栏下拉框。",
                parent=self.root,
            )
            return

        data_dir = self.set_data_dir_var.get().strip()
        if not data_dir:
            messagebox.showerror("设置无效", "数据目录不能为空。", parent=self.root)
            return
        normalized_dir = os.path.expandvars(os.path.expanduser(data_dir))
        try:
            normalized_dir = str(Path(normalized_dir).resolve())
        except OSError:
            messagebox.showerror("设置无效", "数据目录路径不合法。", parent=self.root)
            return

        values = {
            "provider": self.set_provider_var.get().strip(),
            "api_key": self.set_api_key_var.get().strip(),
            "base_url": self.set_base_url_var.get().strip(),
            "model": self.set_model_var.get().strip(),
            "temperature": temperature,
            "max_tokens": max_tokens,
            "timeout": timeout,
            "data_dir": normalized_dir,
            "autosave_interval": interval,
            "max_versions": max_versions,
            "save_txt": self.set_txt_var.get(),
            "save_docx": self.set_docx_var.get(),
            "save_json": self.set_json_var.get(),
            "clipboard_enabled": self.set_clipboard_enabled_var.get(),
            "clipboard_mode": self.set_clipboard_mode_var.get(),
            "word_sync_enabled": self.set_word_sync_enabled_var.get(),
            "word_sync_poll_ms": word_sync_seconds * 1000,
            "doc_watch_enabled": self.set_docx_watch_enabled_var.get(),
            "doc_watch_path": docx_watch_path,
            "doc_watch_interval_ms": docx_watch_interval_ms,
            "doc_watch_stale_warn_minutes": docx_watch_stale_minutes,
            "wps_backup_enabled": self.set_wps_backup_enabled_var.get(),
            "wps_native_enabled": self.set_wps_native_enabled_var.get(),
        }

        old_word_sync_enabled = self.config.word_sync_enabled
        old_data_dir = self.storage.data_dir
        new_data_path = Path(normalized_dir)
        migrated = False
        if new_data_path.resolve() != Path(old_data_dir).resolve():
            choice = messagebox.askyesnocancel(
                "修改数据目录",
                f"新数据目录：\n{normalized_dir}\n\n"
                "是：把旧目录数据复制到新目录（推荐）\n"
                "否：只切换路径，不复制旧数据\n"
                "取消：不保存本次设置\n\n"
                "无论选择哪项，都需重启后才使用新目录；当前会话继续写入旧目录。",
                parent=self.root,
            )
            if choice is None:
                return
            if choice:
                old_resolved = Path(old_data_dir).resolve()
                new_resolved = new_data_path.resolve()
                if (
                    new_resolved.is_relative_to(old_resolved)
                    or old_resolved.is_relative_to(new_resolved)
                ):
                    messagebox.showerror(
                        "目录不合法",
                        "新旧数据目录不能相同，也不能互相嵌套。请选择另一个空目录。",
                        parent=self.root,
                    )
                    return
                if self._get_editor_text() != self.last_saved_text:
                    if not self._save_now(
                        source="manual",
                        note="切换数据目录前保存",
                        force=True,
                        previous_text=self.last_saved_text,
                    ):
                        if not messagebox.askyesno(
                            "当前内容未保存",
                            "当前内容保存失败，复制出的数据可能不完整。仍要继续复制吗？",
                            parent=self.root,
                        ):
                            return
                try:
                    new_data_path.mkdir(parents=True, exist_ok=True)
                    if any(new_data_path.iterdir()):
                        if not messagebox.askyesno(
                            "目标目录非空",
                            "目标目录中已有文件，复制会覆盖同名文件。是否继续？",
                            parent=self.root,
                        ):
                            return
                    self._set_status("正在复制数据目录，请稍候…", "info")
                    self.root.update_idletasks()
                    shutil.copytree(
                        old_data_dir, new_data_path, dirs_exist_ok=True
                    )
                    migrated = True
                    self.logger.info(
                        "数据目录已复制：%s -> %s", old_data_dir, new_data_path
                    )
                except OSError as exc:
                    messagebox.showerror(
                        "复制失败",
                        f"无法复制数据目录：{exc}\n设置未保存，请检查目录权限。",
                        parent=self.root,
                    )
                    self.logger.exception("复制数据目录失败")
                    return

        issue_start = len(self.config.issues)
        self.config.apply_mapping(values)
        new_issues = self.config.issues[issue_start:]
        try:
            self.config.save()
        except OSError as exc:
            messagebox.showerror(
                "设置保存失败", f"无法写入 config.ini：{exc}", parent=self.root
            )
            self.logger.exception("写入配置文件失败")
            return

        # 若已把旧目录复制到新目录，可以当场切换存储对象，避免“设置已保存
        # 但仍在旧目录写”造成两处数据分叉。未复制时保守地等重启。
        switched_storage = False
        if migrated and Path(normalized_dir).resolve() != Path(old_data_dir).resolve():
            try:
                new_storage = StorageManager(self.config, self.cipher, self.logger)
                new_versions = VersionManager(
                    self.config, self.cipher, self.logger
                )
                self.storage = new_storage
                self.versions = new_versions
                latest = self.versions.latest()
                if latest and latest.sha256 == sha256_text(self._get_editor_text()):
                    self.current_version_id = latest.version_id
                    if not self._document_name:
                        self._document_name = self._clean_document_name(
                            latest.document_name
                        )
                # 把当前编辑区内容再写一遍，确保复制之后、切换之前的任何改动
                # 也不会遗漏。通常不会创建新版本，因为内容未变化。
                self._save_now(
                    source="manual",
                    note="切换数据目录后确认写入",
                    force=True,
                    previous_text=self.last_saved_text,
                )
                self._refresh_versions(select_id=self.current_version_id)
                setup_logging(self.config)
                switched_storage = True
                self.logger.info("运行中数据目录已切换到：%s", self.storage.data_dir)
            except Exception as exc:
                self.logger.exception("切换数据目录运行实例失败")
                messagebox.showerror(
                    "数据目录切换失败",
                    f"配置已保存，但当前会话未能切换到新目录：{exc}\n"
                    "请重启程序后使用新目录。",
                    parent=self.root,
                )

        # 立即生效的部分：AI 客户端、自动保存周期、剪贴板开关、保存格式等。
        self.ai_client = AIClient(
            self.config, self.logger, log_dir=self.storage.data_dir / "logs"
        )
        self.clipboard_enabled_var.set(self.config.clipboard_enabled)
        self.set_clipboard_enabled_var.set(self.config.clipboard_enabled)
        if hasattr(self, "clipboard_monitor"):
            self.clipboard_monitor.set_enabled(self.config.clipboard_enabled)
        # 若用户把所有格式都关闭，config.validate 会强制启用 TXT，回写界面状态。
        self.set_txt_var.set(self.config.save_txt)
        self.set_docx_var.set(self.config.save_docx)
        self.set_json_var.set(self.config.save_json)
        self.set_interval_var.set(str(self.config.autosave_interval))
        if hasattr(self, "toolbar_interval_combo"):
            self._refresh_toolbar_interval_control()
        self.set_word_sync_enabled_var.set(self.config.word_sync_enabled)
        self.set_word_sync_interval_var.set(
            str(max(1, round(self.config.word_sync_poll_ms / 1000)))
        )
        self._apply_word_sync_runtime(self.config.word_sync_enabled)
        if old_word_sync_enabled != self.config.word_sync_enabled:
            self.logger.info(
                "Word 后台同步开关已更新：%s",
                "开启" if self.config.word_sync_enabled else "关闭",
            )
        self.set_docx_watch_enabled_var.set(self.config.doc_watch_enabled)
        self.set_docx_watch_path_var.set(self.config.doc_watch_path)
        self.set_docx_watch_interval_var.set(
            str(self.config.doc_watch_interval_ms)
        )
        self.set_docx_watch_stale_var.set(
            str(self.config.doc_watch_stale_warn_minutes)
        )
        self._apply_docx_watch_runtime(
            self.config.doc_watch_enabled,
            path=self.config.doc_watch_path,
        )
        self.set_wps_backup_enabled_var.set(self.config.wps_backup_enabled)
        self.set_wps_native_enabled_var.set(self.config.wps_native_enabled)
        self._sync_wps_backup_runtime()
        self._update_word_recovery_info()
        self._update_docx_watch_recovery_info()
        self._schedule_autosave()
        self._update_save_state()
        self.logger.info(
            "设置已保存：provider=%s model=%s interval=%d word_sync=%s/%dms",
            self.config.provider,
            self.config.model,
            self.config.autosave_interval,
            "on" if self.config.word_sync_enabled else "off",
            self.config.word_sync_poll_ms,
        )
        self._set_status("设置已保存。", "success")

        restart_notes: list[str] = []
        if Path(normalized_dir).resolve() != Path(old_data_dir).resolve():
            if switched_storage:
                restart_notes.append(
                    "旧数据已复制到新目录，当前会话已直接切换，无需重启。"
                )
            elif migrated:
                restart_notes.append(
                    "旧数据已复制到新目录，但当前会话切换失败；请重启后使用新目录。"
                )
            else:
                restart_notes.append(
                    "数据目录修改将在重启后生效；当前会话继续写入原目录。"
                    "未复制旧数据，如新目录中没有原稿，重启后可能显示空白。"
                )
        if new_issues:
            restart_notes.extend(new_issues)

        messagebox.showinfo(
            "设置已保存",
            "设置已写入 config.ini。"
            + ("\n\n" + "\n".join(f"• {item}" for item in restart_notes) if restart_notes else ""),
            parent=self.root,
        )

    # ==================================================================
    # 打开目录 / 队列轮询 / 关闭
    # ==================================================================
    def _open_data_dir(self) -> None:
        self._open_path(self.storage.data_dir)

    def _open_versions_dir(self) -> None:
        self._open_path(self.versions.versions_dir)

    def _open_config_file(self) -> None:
        self._open_path(self.config.config_path)

    def _open_path(self, path: Path) -> None:
        try:
            path = Path(path)
            if not path.exists() and path.suffix == "":
                path.mkdir(parents=True, exist_ok=True)
            if sys_platform_windows():
                os.startfile(str(path))  # type: ignore[attr-defined]
            else:
                subprocess.Popen(["xdg-open", str(path)])
        except Exception as exc:
            messagebox.showerror("打开失败", f"无法打开：{path}\n{exc}", parent=self.root)
            self.logger.warning("打开路径失败 %s：%s", path, exc)

    def _poll_queues(self) -> None:
        """主线程轮询后台线程结果，避免跨线程操作 tkinter。"""
        if self._closing:
            return
        while True:
            try:
                kind, payload = self._result_queue.get_nowait()
            except queue.Empty:
                break
            except Exception:
                continue

            if kind == "ai_ok" and isinstance(payload, AIResult):
                self._finish_ai_ok(payload)
            elif kind == "ai_error":
                self._finish_ai_error(str(payload))
            elif kind == "word_ok":
                if isinstance(payload, ActiveWordDocument):
                    self._finish_word_read(payload)
                else:
                    self._finish_word_read(ActiveWordDocument(text=str(payload)))
            elif kind == "word_error":
                self.word_reading = False
                self.word_button.state(["!disabled"])
                if hasattr(self, "word_read_button"):
                    self.word_read_button.state(["!disabled"])
                hint = (
                    "\n\n如果使用的是 WPS：请从顶部“选择来源”选择文件。"
                    "文件监视不需要 COM，在 WPS 中保存后自动镜像。"
                )
                self._set_status(
                    "Word 读取失败：" + str(payload) + hint, "danger"
                )
                messagebox.showerror(
                    "Word 读取失败", str(payload) + hint, parent=self.root
                )
                self.logger.warning(
                    "Word 读取失败：%s（已提示 WPS 用户改用文件监视）",
                    payload,
                )
            elif kind == "word_sync_state":
                try:
                    session, state = payload  # type: ignore[misc]
                    if isinstance(state, WordSyncState):
                        self._handle_word_sync_state(int(session), state)
                except (TypeError, ValueError):
                    self.logger.warning("收到格式异常的 Word 同步状态消息")
                except Exception:
                    self.logger.exception("处理 Word 同步状态时失败")
            elif kind == "word_sync_snapshot":
                try:
                    session, snapshot = payload  # type: ignore[misc]
                    if isinstance(snapshot, WordDocumentSnapshot):
                        self._handle_word_sync_snapshot(int(session), snapshot)
                except (TypeError, ValueError):
                    self.logger.warning("收到格式异常的 Word 同步快照消息")
                except Exception:
                    self.logger.exception("处理 Word 同步快照时失败")
            elif kind == "docx_watch_state":
                try:
                    session, state = payload  # type: ignore[misc]
                    if isinstance(state, DocxWatchState):
                        self._handle_docx_watch_state(int(session), state)
                except (TypeError, ValueError):
                    self.logger.warning("收到格式异常的文件监视状态消息")
                except Exception:
                    self.logger.exception("处理文件监视状态时失败")
            elif kind == "docx_watch_snapshot":
                try:
                    session, snapshot = payload  # type: ignore[misc]
                    if isinstance(snapshot, DocxWatchSnapshot):
                        self._handle_docx_watch_snapshot(
                            int(session), snapshot
                        )
                except (TypeError, ValueError):
                    self.logger.warning("收到格式异常的文件监视快照消息")
                except Exception:
                    self.logger.exception("处理文件监视快照时失败")
            elif kind == "wps_backup_snapshot":
                try:
                    session, snapshot = payload  # type: ignore[misc]
                    if isinstance(snapshot, WpsBackupSnapshot):
                        self._handle_wps_backup_snapshot(
                            int(session), snapshot
                        )
                except (TypeError, ValueError):
                    self.logger.warning("收到格式异常的 WPS 草稿消息")
                except Exception:
                    self.logger.exception("处理 WPS 草稿快照时失败")

        self._queue_after_id = self.root.after(100, self._poll_queues)

    def _set_status(self, message: str, kind: str = "info") -> None:
        """更新底部状态栏，kind 可选 info/success/warning/danger。"""
        style_map = {
            "info": "Info.TLabel",
            "success": "Success.TLabel",
            "warning": "Warning.TLabel",
            "danger": "Danger.TLabel",
        }
        try:
            self._last_status_message = message
            self.status_var.set(message.splitlines()[0] if message else "")
            self.status_label.configure(style=style_map.get(kind, "Info.TLabel"))
        except (tk.TclError, AttributeError):
            pass

    def _on_close(self) -> None:
        if self._closing:
            return
        text = self._get_editor_text()
        if text != self.last_saved_text:
            ok = self._save_now(
                source="exit",
                note="退出前自动保存",
                previous_text=self.last_saved_text,
                force=True,
            )
            if not ok:
                if not messagebox.askyesno(
                    "保存失败",
                    "退出前保存失败。仍要退出吗？\n"
                    "未保存内容可能无法恢复，建议取消并检查数据目录/日志。",
                    parent=self.root,
                ):
                    return
        self._closing = True
        try:
            self._stop_word_sync_monitor(flush=False)
        except Exception:
            self.logger.exception("关闭时停止 Word 后台同步失败")
        try:
            self._stop_docx_watch_monitor(flush=False)
        except Exception:
            self.logger.exception("关闭时停止文件监视失败")
        try:
            if hasattr(self, "clipboard_monitor"):
                self.clipboard_monitor.stop()
        except Exception:
            pass
        for after_id in (
            self._autosave_after_id,
            self._section_after_id,
            self._queue_after_id,
            self._preview_after_id,
            self._layout_after_id,
        ):
            if after_id:
                try:
                    self.root.after_cancel(after_id)
                except tk.TclError:
                    pass
        self.logger.info("应用退出")
        self.root.destroy()


class VersionCompareWindow:
    """历史版本与当前编辑区的并排差异对比窗口。"""

    def __init__(self, app: PaperAssistantApp, version_id: str) -> None:
        self.app = app
        self.version_id = version_id
        self._syncing = False

        self.win = tk.Toplevel(app.root)
        self.win.title("版本对比 · 历史版本 ↔ 当前编辑区")
        self.win.transient(app.root)
        self.win.minsize(760, 460)
        self.win.protocol("WM_DELETE_WINDOW", self.close)
        self.win.bind("<Escape>", lambda _event: self.close())

        width, height = 1180, 760
        screen_w = self.win.winfo_screenwidth()
        screen_h = self.win.winfo_screenheight()
        width = min(width, max(760, screen_w - 80))
        height = min(height, max(460, screen_h - 80))
        x = max(0, (screen_w - width) // 2)
        y = max(0, (screen_h - height) // 2)
        self.win.geometry(f"{width}x{height}+{x}+{y}")

        self._build()
        self.refresh()

    # ------------------------------------------------------------------
    # 构建
    # ------------------------------------------------------------------
    def _build(self) -> None:
        outer = ttk.Frame(self.win, padding=10)
        outer.pack(fill=tk.BOTH, expand=True)
        outer.columnconfigure(0, weight=1)
        outer.rowconfigure(1, weight=1)

        header = ttk.Frame(outer)
        header.grid(row=0, column=0, sticky="ew")
        ttk.Label(header, text="版本对比", style="Title.TLabel").pack(
            side=tk.LEFT
        )
        self.stats_var = tk.StringVar(value="")
        ttk.Label(
            header, textvariable=self.stats_var, style="Muted.TLabel"
        ).pack(side=tk.LEFT, padx=(12, 0), pady=(5, 0))

        legend = ttk.Frame(header)
        legend.pack(side=tk.RIGHT)
        tk.Label(
            legend,
            text=" 删除 ",
            background=_COMPARE_DEL_BG,
            foreground=_COMPARE_DEL_FG,
        ).pack(side=tk.LEFT, padx=(4, 0))
        tk.Label(
            legend,
            text=" 新增/修改 ",
            background=_COMPARE_ADD_BG,
            foreground=_COMPARE_ADD_FG,
        ).pack(side=tk.LEFT, padx=(8, 0))

        body = ttk.Frame(outer)
        body.grid(row=1, column=0, sticky="nsew", pady=(8, 0))
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)

        self.vscroll = ttk.Scrollbar(
            body, orient=tk.VERTICAL, command=self._scroll_both
        )
        self.vscroll.grid(row=0, column=1, sticky="ns")

        paned = ttk.Panedwindow(body, orient=tk.HORIZONTAL)
        paned.grid(row=0, column=0, sticky="nsew")
        self.left_title_var = tk.StringVar(value="历史版本")
        self.right_title_var = tk.StringVar(value="当前编辑区")
        left_frame, self.left_title_label, self.left_text = self._build_pane(
            paned, self.left_title_var
        )
        right_frame, self.right_title_label, self.right_text = self._build_pane(
            paned, self.right_title_var
        )
        paned.add(left_frame, weight=1)
        paned.add(right_frame, weight=1)

        footer = ttk.Frame(outer)
        footer.grid(row=2, column=0, sticky="ew", pady=(8, 0))
        self.refresh_button = ttk.Button(
            footer, text="刷新对比", command=self.refresh
        )
        self.refresh_button.pack(side=tk.LEFT)
        ttk.Button(footer, text="关闭", command=self.close).pack(side=tk.RIGHT)
        ttk.Label(
            footer,
            text="左侧为历史版本；右侧为当前编辑区，含未保存修改。",
            style="Muted.TLabel",
        ).pack(side=tk.LEFT, padx=(10, 0))

    def _build_pane(
        self, parent: ttk.Panedwindow, title_var: tk.StringVar
    ) -> tuple[ttk.Frame, ttk.Label, tk.Text]:
        frame = ttk.Frame(parent, padding=(0, 0, 8, 0))
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(1, weight=1)
        label = ttk.Label(frame, textvariable=title_var, style="Muted.TLabel")
        label.grid(row=0, column=0, sticky="w", pady=(0, 4))
        text = tk.Text(
            frame,
            wrap=tk.NONE,
            font=self.app.editor_font,
            tabs=(40,),
            padx=8,
            pady=6,
            relief=tk.FLAT,
            borderwidth=1,
            highlightthickness=1,
            highlightbackground="#cbd5e1",
            background="#ffffff",
            undo=False,
            yscrollcommand=self._on_yview,
        )
        text.grid(row=1, column=0, sticky="nsew")
        hscroll = ttk.Scrollbar(
            frame, orient=tk.HORIZONTAL, command=text.xview
        )
        hscroll.grid(row=2, column=0, sticky="ew")
        text.configure(xscrollcommand=hscroll.set)
        text.tag_configure("lineno", foreground=COLORS["muted"])
        text.tag_configure(
            "del",
            background=_COMPARE_DEL_BG,
            foreground=_COMPARE_DEL_FG,
            overstrike=True,
        )
        text.tag_configure(
            "add", background=_COMPARE_ADD_BG, foreground=_COMPARE_ADD_FG
        )
        text.tag_configure("del_ctx", background=_COMPARE_DEL_CTX_BG)
        text.tag_configure("add_ctx", background=_COMPARE_ADD_CTX_BG)
        text.tag_configure("gap", background=_COMPARE_GAP_BG)
        text.tag_configure(
            "notice", foreground="#b45309", background="#fffbeb"
        )
        text.configure(state=tk.DISABLED)
        return frame, label, text

    # ------------------------------------------------------------------
    # 生命周期与刷新
    # ------------------------------------------------------------------
    def exists(self) -> bool:
        try:
            return bool(self.win.winfo_exists())
        except tk.TclError:
            return False

    def show_version(self, version_id: str) -> None:
        self.version_id = version_id
        self.refresh()
        self.win.deiconify()
        self.win.lift()
        self.win.focus_set()

    def close(self) -> None:
        if self.app.version_compare_window is self:
            self.app.version_compare_window = None
        try:
            self.win.destroy()
        except tk.TclError:
            pass

    def refresh(self) -> None:
        try:
            snapshot = self.app.versions.get_version(self.version_id)
        except VersionError as exc:
            self.stats_var.set("该版本已删除或无法读取")
            self.refresh_button.state(["disabled"])
            has_content = bool(self.left_text.get("1.0", "end-1c"))
            if not has_content:
                self._show_notice(str(exc))
            return
        except Exception as exc:
            self.app.logger.exception("读取对比版本失败")
            self.stats_var.set("读取版本失败")
            self.refresh_button.state(["disabled"])
            self._show_notice(f"读取版本失败：{exc}")
            return

        self.refresh_button.state(["!disabled"])
        old_text = snapshot.text
        current = self.app._get_editor_text()
        old_line_count = old_text.count("\n") + (1 if old_text else 0)
        new_line_count = current.count("\n") + (1 if current else 0)
        if old_line_count + new_line_count > _COMPARE_MAX_SOURCE_LINES:
            self.stats_var.set(
                f"文档过大（超过 {_COMPARE_MAX_SOURCE_LINES} 行），"
                "暂不支持并排对比"
            )
            self._clear_panes()
            return

        result = build_side_by_side_diff(
            old_text, current, max_inline_chars=_COMPARE_INLINE_LIMIT
        )

        record = snapshot.record
        source = _SOURCE_LABELS.get(record.source, record.source)
        document = (
            f" · {record.document_name}" if record.document_name else ""
        )
        self.left_title_var.set(
            f"历史版本 · {self.app._format_version_time(record.created_at)}"
            f" · {source}{document} · {format_size(len(old_text))}"
        )
        unsaved = current != self.app.last_saved_text
        self.right_title_var.set(
            "当前编辑区（含未保存修改）"
            if unsaved
            else "当前编辑区（已保存）"
        )
        self.right_title_label.configure(
            style="Warning.TLabel" if unsaved else "Success.TLabel"
        )

        if not old_text and not current:
            stats = "两侧均为空"
        elif result.identical:
            stats = "两侧内容一致"
        elif result.changed_rows == 0:
            stats = "内容一致（仅行尾换行不同）"
        else:
            stats = (
                f"新增 {result.added_chars} 字符 · "
                f"删除 {result.deleted_chars} 字符 · "
                f"变动 {result.changed_rows} 行"
            )
        if len(result.rows) > _COMPARE_RENDER_ROW_LIMIT:
            stats += f" · 仅显示前 {_COMPARE_RENDER_ROW_LIMIT} 行"
        self.stats_var.set(stats)

        self._render_diff(result.rows)

    def _show_notice(self, message: str) -> None:
        self._clear_panes()
        for widget, text in ((self.left_text, message), (self.right_text, "")):
            widget.configure(state=tk.NORMAL)
            if text:
                widget.insert("1.0", text, ("notice",))
            widget.configure(state=tk.DISABLED)

    def _clear_panes(self) -> None:
        for widget in (self.left_text, self.right_text):
            widget.configure(state=tk.NORMAL)
            widget.delete("1.0", tk.END)
            widget.configure(state=tk.DISABLED)

    # ------------------------------------------------------------------
    # 渲染与滚动
    # ------------------------------------------------------------------
    def _render_diff(self, rows: list[DiffRow]) -> None:
        line_numbers = [
            number
            for row in rows
            for number in (row.old_line_no, row.new_line_no)
            if number is not None
        ]
        width = max(4, len(str(max(line_numbers, default=1))))
        self._render_side(self.left_text, rows, "old", width)
        self._render_side(self.right_text, rows, "new", width)
        self.left_text.yview_moveto(0)
        self.right_text.yview_moveto(0)

    def _render_side(
        self,
        widget: tk.Text,
        rows: list[DiffRow],
        side: str,
        lineno_width: int,
    ) -> None:
        widget.configure(state=tk.NORMAL)
        widget.delete("1.0", tk.END)
        self._syncing = True
        try:
            visible = rows[:_COMPARE_RENDER_ROW_LIMIT]
            for row in visible:
                line_no = (
                    row.old_line_no if side == "old" else row.new_line_no
                )
                if line_no is not None:
                    widget.insert(
                        "end",
                        f"{line_no:>{lineno_width}} │ ",
                        ("lineno",),
                    )
                else:
                    widget.insert(
                        "end", " " * (lineno_width + 3), ("lineno",)
                    )

                segments = (
                    row.old_segments if side == "old" else row.new_segments
                )
                context_tag = ""
                if row.kind != "equal":
                    context_tag = "del_ctx" if side == "old" else "add_ctx"
                if not segments:
                    widget.insert("end", " ", ("gap",))
                else:
                    for segment in segments:
                        if not segment.text:
                            continue
                        if segment.kind == "delete":
                            widget.insert("end", segment.text, ("del",))
                        elif segment.kind == "insert":
                            widget.insert("end", segment.text, ("add",))
                        elif context_tag:
                            widget.insert(
                                "end", segment.text, (context_tag,)
                            )
                        else:
                            widget.insert("end", segment.text)
                widget.insert("end", "\n")

            if len(rows) > _COMPARE_RENDER_ROW_LIMIT:
                omitted = len(rows) - _COMPARE_RENDER_ROW_LIMIT
                widget.insert(
                    "end",
                    f"……（其余 {omitted} 行已省略）\n",
                    ("notice",),
                )
        finally:
            self._syncing = False
        widget.configure(state=tk.DISABLED)

    def _scroll_both(self, *args: object) -> None:
        self.left_text.yview(*args)
        self.right_text.yview(*args)

    def _on_yview(self, first: str, last: str) -> None:
        self.vscroll.set(first, last)
        if self._syncing:
            return
        self._syncing = True
        try:
            self.left_text.yview_moveto(first)
            self.right_text.yview_moveto(first)
        finally:
            self._syncing = False


def sys_platform_windows() -> bool:
    """判断是否为 Windows，便于在非 Windows 环境给出替代打开方式。"""
    import sys

    return sys.platform.startswith("win")
