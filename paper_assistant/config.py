"""配置文件读写模块。

配置文件使用标准 INI 格式，默认位于项目根目录的 ``config.ini``。
设计原则：
- 所有可调参数集中在这里，源码中不硬编码 API Key；
- 读取失败、数值越界时给出默认值并记录问题，不让程序直接崩溃；
- 保存配置时采用原子写入，避免写坏配置文件。

注意：API Key 和加密口令默认保存在本机 config.ini 中，属于明文配置。
请勿把 config.ini 上传到网盘、Git 仓库或发送给他人。
"""

from __future__ import annotations

import configparser
import os
from dataclasses import dataclass, field
from pathlib import Path

from .docx_watch import (
    DOC_WATCH_INTERVAL_MAX_MS,
    DOC_WATCH_INTERVAL_MIN_MS,
    DOC_WATCH_STALE_MAX_MINUTES,
    DOC_WATCH_STALE_MIN_MINUTES,
    validate_docx_watch_path,
)
from .utils import atomic_write_text

# AI 服务的系统提示词默认值。用户可以在 config.ini 的 system_prompt 中覆盖。
DEFAULT_SYSTEM_PROMPT = (
    "你是一名严谨、克制的学术论文写作助手，擅长中文学术表达。"
    "你只根据用户提供的原文工作，不得编造事实、数据、文献或结论；"
    "保留原文中的引用标记、数字、专业术语和逻辑关系。"
    "除非任务要求，否则只输出可直接替换或插入的正文，"
    "不要输出解释、寒暄、标题或 Markdown 代码块。"
)

VALID_PROVIDERS = ("anthropic", "openai_compatible")
VALID_CLIPBOARD_MODES = ("auto", "append", "replace", "ask")

# 自动保存间隔范围与常用预设（秒）。工具栏下拉和设置页共用。
AUTOSAVE_INTERVAL_MIN = 5
AUTOSAVE_INTERVAL_MAX = 3600
AUTOSAVE_INTERVAL_PRESETS = (5, 10, 20, 30, 60)


def autosave_interval_choices(current: int) -> list[int]:
    """返回预设值加当前值的升序去重列表；越界时按合法范围收敛。"""
    try:
        seconds = int(current)
    except (TypeError, ValueError):
        seconds = 20
    seconds = min(AUTOSAVE_INTERVAL_MAX, max(AUTOSAVE_INTERVAL_MIN, seconds))
    return sorted(set(AUTOSAVE_INTERVAL_PRESETS) | {seconds})


def _env_first(*names: str) -> str:
    """按顺序读取环境变量，返回第一个非空值。"""
    for name in names:
        value = os.environ.get(name, "").strip()
        if value:
            return value
    return ""


def _parse_bool(value: str | bool | None, default: bool) -> bool:
    """把 INI 中的常见布尔写法转换为 bool。"""
    if isinstance(value, bool):
        return value
    if value is None:
        return default
    lowered = str(value).strip().lower()
    if lowered in {"1", "true", "yes", "on", "是", "开", "开启"}:
        return True
    if lowered in {"0", "false", "no", "off", "否", "关", "关闭"}:
        return False
    return default


def _parse_int(value: str | int | None, default: int) -> int:
    """安全解析整数，失败时使用默认值。"""
    try:
        return int(str(value).strip())
    except (TypeError, ValueError):
        return default


def _parse_float(value: str | float | None, default: float) -> float:
    """安全解析浮点数，失败时使用默认值。"""
    try:
        return float(str(value).strip())
    except (TypeError, ValueError):
        return default


def _clamp(
    value: int | float,
    minimum: int | float,
    maximum: int | float,
    name: str,
    issues: list[str],
) -> int | float:
    """限制数值范围，并把越界情况记录到问题列表。"""
    if value < minimum:
        issues.append(f"{name}={value} 过小，已调整为 {minimum}")
        return minimum
    if value > maximum:
        issues.append(f"{name}={value} 过大，已调整为 {maximum}")
        return maximum
    return value


@dataclass
class AppConfig:
    """应用配置的运行时表示。

    字段名尽量与 INI 中的键保持一致，便于 GUI 设置页读取和写回。
    """

    config_path: Path

    # [app]
    app_name: str = "论文实时写作助手"
    data_dir: str = "data"
    autosave_interval: int = 20
    max_versions: int = 500

    # [clipboard]
    clipboard_enabled: bool = True
    clipboard_mode: str = "auto"
    clipboard_poll_ms: int = 800
    clipboard_min_chars: int = 3

    # [word_sync]
    word_sync_enabled: bool = True
    word_sync_poll_ms: int = 2000

    # [doc_watch]
    # 监视一个已打开的 .docx（WPS/Word 均可），只读取磁盘文件，不调用 COM。
    doc_watch_enabled: bool = False
    doc_watch_path: str = ""
    doc_watch_interval_ms: int = 2000
    doc_watch_stale_warn_minutes: int = 10
    # 实验功能：读取 WPS 本地备份快照，弥补“未保存内容看不到”的缺口。
    # 仅当 doc_watch_enabled=True 且 doc_watch_path 非空时生效。
    wps_backup_enabled: bool = False
    # 实验：允许把 WPS 原生 .wps 文件作为主监视目标（格式不保证）。
    wps_native_enabled: bool = False

    # [storage]
    save_txt: bool = True
    save_docx: bool = True
    save_json: bool = True
    backup_every_save: bool = True
    max_backups: int = 200
    max_increments: int = 2000

    # [ai]
    provider: str = "anthropic"
    api_key: str = ""
    base_url: str = ""
    model: str = "claude-opus-5-5"
    fallback_model: str = "claude-opus-4-8"
    anthropic_fallbacks: bool = True
    temperature: float = 0.7
    max_tokens: int = 8192
    timeout: int = 120
    max_input_chars: int = 30000
    system_prompt: str = DEFAULT_SYSTEM_PROMPT

    # [security]
    encryption_enabled: bool = False
    encryption_passphrase: str = ""

    # 读取配置时发现的非致命问题，供日志或界面提示。
    issues: list[str] = field(default_factory=list)

    # ------------------------------------------------------------------
    # 路径与密钥
    # ------------------------------------------------------------------
    @property
    def resolved_data_dir(self) -> Path:
        """返回数据目录的绝对路径。

        相对路径始终相对于 config.ini 所在目录解析，而不是相对于
        用户当前启动命令行的目录。这样双击启动和命令行启动结果一致。
        """
        raw = Path(self.data_dir).expanduser()
        if not raw.is_absolute():
            raw = self.config_path.parent / raw
        return raw.resolve()

    @property
    def effective_api_key(self) -> str:
        """返回当前应使用的 API Key。

        优先级：config.ini 中的显式配置 > 环境变量。
        默认 Claude 使用 ANTHROPIC_API_KEY；OpenAI 兼容接口使用
        PAPER_ASSISTANT_API_KEY 或 OPENAI_API_KEY。
        """
        if self.api_key.strip():
            return self.api_key.strip()
        if self.provider == "anthropic":
            return _env_first("ANTHROPIC_API_KEY")
        return _env_first("PAPER_ASSISTANT_API_KEY", "OPENAI_API_KEY")

    @property
    def effective_passphrase(self) -> str:
        """返回加密口令，允许通过环境变量避免写进配置文件。"""
        return self.encryption_passphrase.strip() or _env_first(
            "PAPER_ASSISTANT_PASSPHRASE"
        )

    @property
    def provider_display_name(self) -> str:
        """返回给用户看的接口类型名称。"""
        if self.provider == "anthropic":
            return "Anthropic（Claude 官方 SDK）"
        return "OpenAI 兼容接口"

    # ------------------------------------------------------------------
    # 读取
    # ------------------------------------------------------------------
    @classmethod
    def load(cls, config_path: str | Path) -> "AppConfig":
        """读取配置文件；文件不存在时生成默认配置。

        即使某些值格式错误，也尽量返回一个可运行的配置对象，并把
        问题记录在 ``issues`` 中，由入口或日志统一提示。
        """
        path = Path(config_path).expanduser().resolve()
        if not path.exists():
            config = cls(config_path=path)
            config.save()
            config.issues.append(f"未找到配置文件，已生成默认配置：{path}")
            return config

        parser = configparser.RawConfigParser(interpolation=None)
        issues: list[str] = []
        try:
            read_ok = parser.read(path, encoding="utf-8-sig")
            if not read_ok:
                issues.append("配置文件读取为空，已使用默认设置。")
        except (OSError, configparser.Error) as exc:
            issues.append(f"配置文件读取失败，已使用默认设置：{exc}")
            parser = configparser.RawConfigParser(interpolation=None)

        def get(section: str, key: str, default: str) -> str:
            try:
                return parser.get(section, key, fallback=default)
            except configparser.Error:
                return default

        config = cls(
            config_path=path,
            app_name=get("app", "name", "论文实时写作助手").strip()
            or "论文实时写作助手",
            data_dir=get("app", "data_dir", "data").strip() or "data",
            autosave_interval=_parse_int(
                get("app", "autosave_interval", "20"), 20
            ),
            max_versions=_parse_int(get("app", "max_versions", "500"), 500),
            clipboard_enabled=_parse_bool(
                get("clipboard", "enabled", "true"), True
            ),
            clipboard_mode=get("clipboard", "mode", "auto").strip().lower(),
            clipboard_poll_ms=_parse_int(
                get("clipboard", "poll_interval_ms", "800"), 800
            ),
            clipboard_min_chars=_parse_int(
                get("clipboard", "min_chars", "3"), 3
            ),
            word_sync_enabled=_parse_bool(
                get("word_sync", "enabled", "true"), True
            ),
            word_sync_poll_ms=_parse_int(
                get("word_sync", "poll_interval_ms", "2000"), 2000
            ),
            doc_watch_enabled=_parse_bool(
                get("doc_watch", "enabled", "false"), False
            ),
            doc_watch_path=get("doc_watch", "path", "").strip(),
            doc_watch_interval_ms=_parse_int(
                get("doc_watch", "interval_ms", "2000"), 2000
            ),
            doc_watch_stale_warn_minutes=_parse_int(
                get("doc_watch", "stale_warn_minutes", "10"), 10
            ),
            wps_backup_enabled=_parse_bool(
                get("doc_watch", "wps_backup_enabled", "false"), False
            ),
            wps_native_enabled=_parse_bool(
                get("doc_watch", "wps_native_enabled", "false"), False
            ),
            save_txt=_parse_bool(get("storage", "save_txt", "true"), True),
            save_docx=_parse_bool(get("storage", "save_docx", "true"), True),
            save_json=_parse_bool(get("storage", "save_json", "true"), True),
            backup_every_save=_parse_bool(
                get("storage", "backup_every_save", "true"), True
            ),
            max_backups=_parse_int(get("storage", "max_backups", "200"), 200),
            max_increments=_parse_int(
                get("storage", "max_increments", "2000"), 2000
            ),
            provider=get("ai", "provider", "anthropic").strip().lower(),
            api_key=get("ai", "api_key", "").strip(),
            base_url=get("ai", "base_url", "").strip(),
            model=get("ai", "model", "claude-opus-5-5").strip()
            or "claude-opus-5-5",
            fallback_model=get("ai", "fallback_model", "claude-opus-4-8").strip(),
            anthropic_fallbacks=_parse_bool(
                get("ai", "anthropic_fallbacks", "true"), True
            ),
            temperature=_parse_float(get("ai", "temperature", "0.7"), 0.7),
            max_tokens=_parse_int(get("ai", "max_tokens", "8192"), 8192),
            timeout=_parse_int(get("ai", "timeout", "120"), 120),
            max_input_chars=_parse_int(
                get("ai", "max_input_chars", "30000"), 30000
            ),
            system_prompt=get("ai", "system_prompt", DEFAULT_SYSTEM_PROMPT).strip()
            or DEFAULT_SYSTEM_PROMPT,
            encryption_enabled=_parse_bool(
                get("security", "encryption_enabled", "false"), False
            ),
            encryption_passphrase=get(
                "security", "encryption_passphrase", ""
            ).strip(),
            issues=issues,
        )
        config.validate()
        return config

    # ------------------------------------------------------------------
    # 校验
    # ------------------------------------------------------------------
    def validate(self) -> list[str]:
        """校验并修正配置值，返回本次新增的问题说明。"""
        before = len(self.issues)
        self.autosave_interval = int(
            _clamp(
                self.autosave_interval,
                AUTOSAVE_INTERVAL_MIN,
                AUTOSAVE_INTERVAL_MAX,
                "自动保存间隔",
                self.issues,
            )
        )
        self.max_versions = int(
            _clamp(self.max_versions, 10, 10000, "最大版本数", self.issues)
        )
        self.clipboard_poll_ms = int(
            _clamp(self.clipboard_poll_ms, 200, 10000, "剪贴板轮询间隔", self.issues)
        )
        self.clipboard_min_chars = int(
            _clamp(self.clipboard_min_chars, 1, 10000, "剪贴板最小长度", self.issues)
        )
        self.word_sync_poll_ms = int(
            _clamp(
                self.word_sync_poll_ms,
                500,
                10000,
                "Word 后台轮询间隔",
                self.issues,
            )
        )
        self.doc_watch_interval_ms = int(
            _clamp(
                self.doc_watch_interval_ms,
                DOC_WATCH_INTERVAL_MIN_MS,
                DOC_WATCH_INTERVAL_MAX_MS,
                "文件监视轮询间隔",
                self.issues,
            )
        )
        self.doc_watch_stale_warn_minutes = int(
            _clamp(
                self.doc_watch_stale_warn_minutes,
                DOC_WATCH_STALE_MIN_MINUTES,
                DOC_WATCH_STALE_MAX_MINUTES,
                "文件监视超时提醒",
                self.issues,
            )
        )
        self.doc_watch_path = self._validate_doc_watch_path(self.doc_watch_path)
        self.max_backups = int(
            _clamp(self.max_backups, 1, 5000, "最大备份数", self.issues)
        )
        self.max_increments = int(
            _clamp(
                self.max_increments,
                10,
                100000,
                "最大增量记录数",
                self.issues,
            )
        )
        self.max_tokens = int(
            _clamp(self.max_tokens, 256, 128000, "max_tokens", self.issues)
        )
        self.timeout = int(
            _clamp(self.timeout, 10, 600, "接口超时时间", self.issues)
        )
        self.max_input_chars = int(
            _clamp(self.max_input_chars, 500, 500000, "最大输入字符数", self.issues)
        )
        if not 0.0 <= self.temperature <= 2.0:
            self.issues.append("temperature 超出 0~2，已调整为 0.7")
            self.temperature = 0.7
        if self.provider not in VALID_PROVIDERS:
            self.issues.append(
                f"provider={self.provider!r} 不支持，已改为 anthropic"
            )
            self.provider = "anthropic"
        if self.clipboard_mode not in VALID_CLIPBOARD_MODES:
            self.issues.append(
                f"clipboard_mode={self.clipboard_mode!r} 不支持，已改为 auto"
            )
            self.clipboard_mode = "auto"
        if not any((self.save_txt, self.save_docx, self.save_json)):
            self.issues.append("至少需要启用一种保存格式，已自动启用 txt。")
            self.save_txt = True
        if not self.model:
            self.issues.append("model 为空，已恢复默认模型。")
            self.model = (
                "claude-opus-5-5"
                if self.provider == "anthropic"
                else "gpt-4.1-mini"
            )
        if self.encryption_enabled and not self.effective_passphrase:
            self.issues.append(
                "已开启加密，但未填写 encryption_passphrase 或环境变量 "
                "PAPER_ASSISTANT_PASSPHRASE。启动时会提示修正。"
            )
        return self.issues[before:]

    def _validate_doc_watch_path(self, value: str) -> str:
        """校验文件监视路径；不合法时清空并记录问题。

        路径不存在是允许的（用户可能稍后才打开/恢复文件），但扩展名、
        ~$ 临时文件和数据目录回环必须在配置层就拦住。
        """
        text = str(value or "").strip()
        if not text:
            return ""
        candidate = Path(text).expanduser()
        if not candidate.is_absolute():
            # 与 data_dir 一致：相对路径相对于 config.ini 所在目录。
            candidate = self.config_path.parent / candidate
        try:
            resolved = candidate.resolve()
        except OSError:
            resolved = candidate.absolute()
        error = validate_docx_watch_path(
            resolved,
            forbidden_dir=self.resolved_data_dir,
            allow_wps=self.wps_native_enabled,
        )
        if error:
            self.issues.append(f"{error}（文件监视路径已清空）")
            return ""
        return str(resolved)

    # ------------------------------------------------------------------
    # 保存
    # ------------------------------------------------------------------
    def render_ini(self) -> str:
        """把当前配置渲染成带中文注释的 INI 文本。"""

        def value(raw: object) -> str:
            # INI 的值只能占一行；内部换行替换为空格。
            return str(raw).replace("\r", " ").replace("\n", " ").strip()

        def boolean(raw: bool) -> str:
            return "true" if raw else "false"

        lines = [
            "# ============================================================",
            "# 论文实时写作助手配置文件",
            "# 修改后请重启程序；GUI 设置页也会写回本文件。",
            "# 安全提示：api_key、encryption_passphrase 以明文保存在本机，",
            "# 请勿提交到 Git 或上传网盘。也可改用环境变量提供密钥。",
            "# ============================================================",
            "",
            "[app]",
            "# 数据目录支持相对路径（相对于本配置文件）或绝对路径。",
            f"name = {value(self.app_name)}",
            f"data_dir = {value(self.data_dir)}",
            "# 自动保存间隔（秒），范围 5~3600；工具栏下拉框和 GUI 设置页均可调整。",
            f"autosave_interval = {value(self.autosave_interval)}",
            "# 历史版本最多保留多少条，超出后自动清理最旧版本。",
            f"max_versions = {value(self.max_versions)}",
            "",
            "[clipboard]",
            "# 是否在启动时开启剪贴板监听。",
            f"enabled = {boolean(self.clipboard_enabled)}",
            "# auto=智能合并，append=追加，replace=替换全文，ask=每次询问。",
            f"mode = {value(self.clipboard_mode)}",
            "# 剪贴板轮询间隔（毫秒）。",
            f"poll_interval_ms = {value(self.clipboard_poll_ms)}",
            "# 忽略过短的剪贴板文本，避免误采集单个字符。",
            f"min_chars = {value(self.clipboard_min_chars)}",
            "",
            "[word_sync]",
            "# 后台读取首次锁定的 Word 文档并实时镜像到编辑区；不修改 Word 文件。",
            f"enabled = {boolean(self.word_sync_enabled)}",
            "# Word COM 轮询间隔（毫秒），范围 500~10000，建议 1000~5000。",
            f"poll_interval_ms = {value(self.word_sync_poll_ms)}",
            "",
            "[doc_watch]",
            "# 监视一个已打开的 .docx（WPS/Word 均可），只读取磁盘文件，不调用 COM。",
            "# 文件未保存时磁盘不变，因此同步延迟约等于“用户保存间隔 + 轮询间隔”。",
            f"enabled = {boolean(self.doc_watch_enabled)}",
            "# 要监视的 .docx 绝对路径；留空表示未选择。",
            f"path = {value(self.doc_watch_path)}",
            "# 文件变化轮询间隔（毫秒），范围 500~10000。",
            f"interval_ms = {value(self.doc_watch_interval_ms)}",
            "# 超过多少分钟没有保存时提示用户在 WPS 中 Ctrl+S，范围 1~1440。",
            f"stale_warn_minutes = {value(self.doc_watch_stale_warn_minutes)}",
            "# 实验：读取 WPS 本地备份快照（默认关闭，失败静默）。",
            "# 依赖 WPS 定时备份，间隔不固定，可能不可用；仅当 enabled=true 且 path 非空时生效。",
            f"wps_backup_enabled = {boolean(self.wps_backup_enabled)}",
            "# 实验：允许把 WPS 原生 .wps 文件作为主监视目标（格式不保证）。",
            f"wps_native_enabled = {boolean(self.wps_native_enabled)}",
            "",
            "[storage]",
            "# 自动保存的三种格式。json 同时记录元数据、章节和当前版本号。",
            f"save_txt = {boolean(self.save_txt)}",
            f"save_docx = {boolean(self.save_docx)}",
            f"save_json = {boolean(self.save_json)}",
            "# 每次内容变化保存时，额外生成一份带时间戳的备份。",
            f"backup_every_save = {boolean(self.backup_every_save)}",
            f"max_backups = {value(self.max_backups)}",
            "# 增量修改记录（带上下文的 unified diff）保留条数。",
            f"max_increments = {value(self.max_increments)}",
            "",
            "[ai]",
            "# provider 可选：anthropic / openai_compatible",
            "# Anthropic 官方 SDK 默认模型：claude-opus-5-5",
            "# 若使用 DeepSeek、通义、Kimi 等，改为 openai_compatible 并填写 base_url。",
            f"provider = {value(self.provider)}",
            f"api_key = {value(self.api_key)}",
            "# Anthropic 通常留空；OpenAI 兼容接口示例：https://api.deepseek.com/v1",
            f"base_url = {value(self.base_url)}",
            f"model = {value(self.model)}",
            "# 仅 Anthropic 使用：服务端拒绝时自动尝试的备用模型。",
            f"fallback_model = {value(self.fallback_model)}",
            f"anthropic_fallbacks = {boolean(self.anthropic_fallbacks)}",
            "# temperature 仅用于 OpenAI 兼容接口；Claude 新模型不接受采样参数。",
            f"temperature = {value(self.temperature)}",
            f"max_tokens = {value(self.max_tokens)}",
            f"timeout = {value(self.timeout)}",
            "# 单次送给模型的文本上限，超过时要求用户选中较短片段。",
            f"max_input_chars = {value(self.max_input_chars)}",
            f"system_prompt = {value(self.system_prompt)}",
            "",
            "[security]",
            "# 可选简单本地加密。开启后所有历史、当前稿和备份均为加密文件，",
            "# 需要导出明文时使用 GUI 的“导出副本”。修改后重启生效。",
            f"encryption_enabled = {boolean(self.encryption_enabled)}",
            f"encryption_passphrase = {value(self.encryption_passphrase)}",
            "",
        ]
        return "\n".join(lines)

    def save(self) -> None:
        """把当前配置写回 config.ini（原子写入，UTF-8 BOM）。"""
        self.validate()
        atomic_write_text(self.config_path, self.render_ini(), encoding="utf-8-sig")

    def apply_mapping(self, values: dict[str, object]) -> None:
        """批量应用设置页传来的字段。

        这里只接受已存在的配置属性，避免拼写错误悄悄创建新字段。
        """
        for key, raw_value in values.items():
            if hasattr(self, key) and key not in {"config_path", "issues"}:
                setattr(self, key, raw_value)
        self.validate()
