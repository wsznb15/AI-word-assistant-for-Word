"""监视一个 DOCX 文件并把内容交给 GUI 镜像（WPS/Word 通用）。

设计目标：
- 完全不调用 COM，不依赖 WPS/Word 是否提供自动化接口；
- 只读取磁盘上的 .docx 文件，不修改、不保存、不锁定源文件；
- 后台线程只做 os.stat 和读文件，通过回调把纯数据交给 GUI 线程；
- 文件未保存时磁盘不变，因此“实时性 = 用户保存间隔 + 轮询间隔”。

线程模型参考 :mod:`paper_assistant.word_sync`：GUI 传入的回调应当只做
``queue.put``，不要在其中操作 tkinter。
"""

from __future__ import annotations

import logging
import os
import threading
import time
from collections.abc import Callable, Iterable
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from .docx_text import read_text_from_path
from .utils import now_iso, sha256_text

STATUS_IDLE = "idle"
STATUS_WAITING = "waiting"
STATUS_READING = "reading"
STATUS_OK = "ok"
STATUS_STALE = "stale"
STATUS_PAUSED = "paused"
STATUS_ERROR = "error"

DOC_WATCH_INTERVAL_MIN_MS = 500
DOC_WATCH_INTERVAL_MAX_MS = 10000
DOC_WATCH_STALE_MIN_MINUTES = 1
DOC_WATCH_STALE_MAX_MINUTES = 1440


@dataclass(frozen=True)
class DocxWatchState:
    """文件监视的当前状态，用于工具栏/状态栏显示。"""

    code: str
    message: str
    path: str = ""
    last_mtime: float = 0.0
    chars: int = 0

    @property
    def is_problem(self) -> bool:
        """暂停或异常；stale 只是提醒，不算读取失败。"""
        return self.code in {STATUS_PAUSED, STATUS_ERROR}

    @property
    def is_ready(self) -> bool:
        return self.code in {STATUS_OK, STATUS_STALE}


@dataclass(frozen=True)
class DocxWatchSnapshot:
    """一次成功读取到的 DOCX 纯文本快照。"""

    path: str
    document_key: str
    name: str
    text: str
    text_hash: str
    captured_at: str
    mtime: float
    size: int


def normalize_document_key(value: str) -> str:
    """规范化文件路径，作为文档去重键（Windows 大小写不敏感）。"""
    text = str(value or "").strip()
    if not text:
        return ""
    return os.path.normcase(os.path.normpath(text)).casefold()


def validate_docx_watch_path(
    path: str | Path | None,
    *,
    forbidden_dir: str | Path | None = None,
    allow_wps: bool = False,
) -> str:
    """校验监视目标；合法时返回空串，否则返回中文错误说明。

    默认只接受 .docx；``allow_wps=True`` 时额外接受 .wps（实验功能）。
    拒绝 WPS/Word 的 ``~$`` 临时文件，并拒绝数据目录内的文件，避免把
    ``data/current.docx`` 当成监视目标造成回环。
    """
    text = str(path or "").strip()
    if not text:
        return "未选择监视文件。"

    try:
        resolved = Path(text).expanduser().resolve()
    except OSError as exc:
        return f"文件路径不合法：{exc}"

    suffix = resolved.suffix.lower()
    if suffix == ".wps" and not allow_wps:
        return (
            "当前未开启 .wps 实验支持；请在设置页勾选"
            "“允许监视 .wps 原生文件（实验）”。"
        )
    if suffix not in {".docx", ".wps"}:
        return (
            "只支持监视 .docx 或 .wps 文件。"
            if allow_wps
            else "只支持监视 .docx 文件。"
        )
    if resolved.name.startswith("~$"):
        return "不能监视 WPS/Word 的 ~$ 临时文件。"
    try:
        if resolved.is_dir():
            return "监视目标必须是文件，不能是文件夹。"
    except OSError:
        pass

    if forbidden_dir is not None:
        try:
            forbidden = Path(forbidden_dir).expanduser().resolve()
        except OSError:
            forbidden = Path(str(forbidden_dir)).absolute()
        try:
            if resolved == forbidden or resolved.is_relative_to(forbidden):
                return "不能监视数据目录内的文件（避免把 current.docx 当监视目标）。"
        except ValueError:
            pass
    return ""


def find_open_docx(
    directories: Iterable[str | Path],
    *,
    allow_wps: bool = False,
    logger: logging.Logger | None = None,
) -> Path | None:
    """在给定的顶层目录中找“当前正在被 WPS/Word 打开”的文档。

    WPS/Word 会创建 owner 锁文件。长文件名的规则是把原文件名前两个
    字符替换成 ``~$``（例：``示例文档.docx`` 对应
    ``~$文档.docx``）；短文件名则兼容 ``~$`` + 完整文件名。
    返回锁文件 mtime 最新的那个原文件；找不到返回 None。

    只扫描一层目录，避免大范围遍历；只读，不创建/修改任何文件。
    """
    allowed = {".docx"}
    if allow_wps:
        allowed.add(".wps")

    seen_dirs: set[str] = set()
    best: tuple[float, Path] | None = None

    for directory in directories:
        text = str(directory or "").strip()
        if not text:
            continue
        try:
            root = Path(text).expanduser().resolve()
        except OSError:
            continue
        key = str(root).casefold()
        if key in seen_dirs or not root.is_dir():
            continue
        seen_dirs.add(key)

        try:
            entries = list(os.scandir(root))
        except OSError as exc:
            if logger is not None:
                logger.debug("无法扫描目录 %s：%s", root, exc)
            continue

        for entry in entries:
            name = entry.name
            if name.startswith("~$"):
                continue
            path = Path(entry.path)
            if path.suffix.lower() not in allowed:
                continue
            try:
                if not entry.is_file():
                    continue
            except OSError:
                continue

            lock_names: list[str] = []
            if len(name) > 2:
                lock_names.append("~$" + name[2:])
            lock_names.append("~$" + name)

            lock_mtime: float | None = None
            matched_lock = ""
            for lock_name in lock_names:
                try:
                    stat = (root / lock_name).stat()
                except OSError:
                    continue
                if lock_mtime is None or stat.st_mtime > lock_mtime:
                    lock_mtime = stat.st_mtime
                    matched_lock = lock_name

            if lock_mtime is None:
                continue
            if best is None or lock_mtime > best[0]:
                best = (lock_mtime, path)
                if logger is not None:
                    logger.debug(
                        "检测到打开的文件：%s（锁文件 %s）",
                        path,
                        matched_lock,
                    )

    return best[1] if best is not None else None


def _format_age(age_seconds: float) -> str:
    """把秒数转换成“刚刚 / N 分钟前 / N 小时前 / N 天前”。"""
    seconds = max(0, int(age_seconds))
    if seconds < 60:
        return "刚刚"
    if seconds < 3600:
        return f"{seconds // 60} 分钟前"
    if seconds < 86400:
        return f"{seconds // 3600} 小时前"
    return f"{seconds // 86400} 天前"


def _clamp_interval_ms(value: int | float) -> int:
    try:
        number = int(value)
    except (TypeError, ValueError):
        number = 2000
    return max(DOC_WATCH_INTERVAL_MIN_MS, min(DOC_WATCH_INTERVAL_MAX_MS, number))


def _clamp_stale_minutes(value: int | float) -> int:
    try:
        number = int(value)
    except (TypeError, ValueError):
        number = 10
    return max(DOC_WATCH_STALE_MIN_MINUTES, min(DOC_WATCH_STALE_MAX_MINUTES, number))


class DocxWatchMonitor:
    """周期检查单个 DOCX 文件的 mtime/size，变化时读取并回调。

    测试可以直接调用 :meth:`poll_once`，不需要启动线程。
    """

    def __init__(
        self,
        *,
        poll_interval_ms: int = 2000,
        stale_warn_minutes: int = 10,
        on_snapshot: Callable[[DocxWatchSnapshot], None],
        on_state: Callable[[DocxWatchState], None],
        reader: Callable[[str], str] | None = None,
        forbidden_dir: str | Path | None = None,
        allow_wps: bool = False,
        retry_delays_ms: tuple[int, ...] = (200, 400, 800),
        clock: Callable[[], float] | None = None,
        logger: logging.Logger | None = None,
    ) -> None:
        self._poll_interval_seconds = _clamp_interval_ms(poll_interval_ms) / 1000.0
        self._stale_warn_minutes = _clamp_stale_minutes(stale_warn_minutes)
        self.on_snapshot = on_snapshot
        self.on_state = on_state
        self.reader = reader or read_text_from_path
        self.forbidden_dir = forbidden_dir
        self.allow_wps = bool(allow_wps)
        self._retry_delays_ms = tuple(max(0, int(delay)) for delay in retry_delays_ms)
        self._clock = clock or time.time
        self.logger = logger or logging.getLogger("paper_assistant")

        self._stop_event = threading.Event()
        self._thread: threading.Thread | None = None
        self._state_lock = threading.RLock()

        self._path = ""
        self._last_mtime_ns: int | None = None
        self._last_size: int | None = None
        self._last_mtime = 0.0
        self._last_text_hash: str | None = None
        self._last_chars = 0
        self._force_read = False
        self._last_state_key: tuple[object, ...] | None = None

    # ------------------------------------------------------------------
    # 生命周期
    # ------------------------------------------------------------------
    @property
    def current_path(self) -> str:
        with self._state_lock:
            return self._path

    @property
    def is_running(self) -> bool:
        thread = self._thread
        return bool(thread and thread.is_alive())

    @property
    def stale_warn_minutes(self) -> int:
        return self._stale_warn_minutes

    def start(self) -> bool:
        """启动后台线程；没有设置路径时返回 False。"""
        with self._state_lock:
            if not self._path:
                return False
        if self.is_running:
            return True
        self._stop_event.clear()
        self._thread = threading.Thread(
            target=self._run, name="docx-watch", daemon=True
        )
        self._thread.start()
        return True

    def stop(self, join_timeout: float = 1.5) -> None:
        """请求停止并短暂等待线程退出；线程是 daemon，不会阻塞程序关闭。"""
        self._stop_event.set()
        thread = self._thread
        if thread and thread.is_alive():
            thread.join(timeout=join_timeout)
        self._thread = None

    def set_interval_ms(self, poll_interval_ms: int) -> None:
        """更新轮询间隔；当前正在等待的一轮结束后生效。"""
        self._poll_interval_seconds = _clamp_interval_ms(poll_interval_ms) / 1000.0
        self.logger.info(
            "文件监视轮询间隔已改为 %.1f 秒", self._poll_interval_seconds
        )

    def set_stale_warn_minutes(self, minutes: int) -> None:
        self._stale_warn_minutes = _clamp_stale_minutes(minutes)

    # ------------------------------------------------------------------
    # 目标
    # ------------------------------------------------------------------
    def set_path(self, path: str | Path | None) -> bool:
        """设置监视目标；校验失败时清空目标并发出 error 状态。"""
        text = str(path or "").strip()
        if not text:
            with self._state_lock:
                self._reset_path_locked("")
            self._emit_state(
                DocxWatchState(code=STATUS_IDLE, message="文件：未监视")
            )
            return False

        error = validate_docx_watch_path(
            text,
            forbidden_dir=self.forbidden_dir,
            allow_wps=self.allow_wps,
        )
        if error:
            with self._state_lock:
                self._reset_path_locked("")
            self._emit_state(
                DocxWatchState(code=STATUS_ERROR, message=error, path=text)
            )
            return False

        try:
            resolved = str(Path(text).expanduser().resolve())
        except OSError as exc:
            with self._state_lock:
                self._reset_path_locked("")
            self._emit_state(
                DocxWatchState(
                    code=STATUS_ERROR,
                    message=f"文件路径不合法：{exc}",
                    path=text,
                )
            )
            return False

        with self._state_lock:
            changed = resolved != self._path
            self._path = resolved
            if changed:
                self._last_mtime_ns = None
                self._last_size = None
                self._last_mtime = 0.0
                self._last_text_hash = None
                self._last_chars = 0
                self._force_read = True

        self._emit_state(
            DocxWatchState(
                code=STATUS_WAITING,
                message=f"文件：等待读取 {Path(resolved).name}…",
                path=resolved,
            )
        )
        return True

    def _reset_path_locked(self, path: str) -> None:
        self._path = path
        self._last_mtime_ns = None
        self._last_size = None
        self._last_mtime = 0.0
        self._last_text_hash = None
        self._last_chars = 0
        self._force_read = False
        self._last_state_key = None

    # ------------------------------------------------------------------
    # 轮询
    # ------------------------------------------------------------------
    def poll_once(self) -> None:
        """执行一次检查；线程循环和测试共用这个入口。"""
        with self._state_lock:
            path = self._path
            force_read = self._force_read
            last_mtime_ns = self._last_mtime_ns
            last_size = self._last_size
            last_mtime = self._last_mtime
            last_chars = self._last_chars

        if not path:
            self._emit_state(
                DocxWatchState(code=STATUS_IDLE, message="文件：未监视")
            )
            return

        name = Path(path).name
        try:
            stat = os.stat(path)
        except FileNotFoundError:
            with self._state_lock:
                self._force_read = True
            self._emit_state(
                DocxWatchState(
                    code=STATUS_PAUSED,
                    message=f"文件：{name} 不存在或已被移走",
                    path=path,
                    last_mtime=last_mtime,
                    chars=last_chars,
                )
            )
            return
        except OSError as exc:
            self._emit_state(
                DocxWatchState(
                    code=STATUS_ERROR,
                    message=f"文件：{name} 无法访问（{exc}）",
                    path=path,
                    last_mtime=last_mtime,
                    chars=last_chars,
                )
            )
            return

        if (
            not force_read
            and last_mtime_ns == stat.st_mtime_ns
            and last_size == stat.st_size
        ):
            self._emit_fresh_state(path, stat)
            return

        with self._state_lock:
            last_state_code = (
                self._last_state_key[0] if self._last_state_key else ""
            )
        # 持续失败时不要每轮都在“正在读取/错误”之间闪烁；只在从正常
        # 状态进入读取时显示一次。
        if last_state_code != STATUS_ERROR:
            self._emit_state(
                DocxWatchState(
                    code=STATUS_READING,
                    message=f"文件：正在读取 {name}…",
                    path=path,
                    last_mtime=stat.st_mtime,
                    chars=last_chars,
                )
            )

        text = self._read_with_retry(path)
        if text is None:
            # 保留上一次内容；不更新 mtime/size，下一次轮询继续重试。
            message = "文件正在保存或被占用，稍后重试。"
            if Path(path).suffix.lower() == ".wps":
                message = (
                    "无法解析该 .wps（可能是 WPS 二进制格式），"
                    "请在 WPS 中另存为 .docx 后再监视。"
                )
            self._emit_state(
                DocxWatchState(
                    code=STATUS_ERROR,
                    message=message,
                    path=path,
                    last_mtime=last_mtime,
                    chars=last_chars,
                )
            )
            return

        try:
            latest_stat = os.stat(path)
        except OSError:
            latest_stat = stat

        text_hash = sha256_text(text)
        with self._state_lock:
            changed = text_hash != self._last_text_hash
            self._last_mtime_ns = latest_stat.st_mtime_ns
            self._last_size = latest_stat.st_size
            self._last_mtime = latest_stat.st_mtime
            self._last_text_hash = text_hash
            self._last_chars = len(text)
            self._force_read = False

        if changed:
            snapshot = DocxWatchSnapshot(
                path=path,
                document_key=normalize_document_key(path),
                name=name,
                text=text,
                text_hash=text_hash,
                captured_at=now_iso(),
                mtime=latest_stat.st_mtime,
                size=latest_stat.st_size,
            )
            self._emit_snapshot(snapshot)

        self._emit_fresh_state(path, latest_stat)

    def _read_with_retry(self, path: str) -> str | None:
        """读取失败时按 200/400/800ms 重试 3 次；停止时立即退出。"""
        last_error: Exception | None = None
        attempts = 1 + len(self._retry_delays_ms)
        for attempt in range(attempts):
            try:
                text = self.reader(path)
                if not isinstance(text, str):
                    raise TypeError("读取器返回的不是字符串")
                return text
            except Exception as exc:  # noqa: BLE001 - 读文件异常类型很多
                last_error = exc
                if attempt >= attempts - 1:
                    break
                delay_ms = self._retry_delays_ms[attempt]
                if delay_ms > 0 and self._stop_event.wait(delay_ms / 1000.0):
                    return None
        with self._state_lock:
            already_error = bool(
                self._last_state_key
                and self._last_state_key[0] == STATUS_ERROR
            )
        if already_error:
            # 文件长期损坏时避免每 2 秒刷一条 warning。
            self.logger.debug("读取 DOCX 仍失败：%s（%s）", path, last_error)
        else:
            self.logger.warning("读取 DOCX 失败：%s（%s）", path, last_error)
        return None

    def _emit_fresh_state(self, path: str, stat: os.stat_result) -> None:
        """按文件 mtime 生成 ok/stale 状态。"""
        name = Path(path).name
        age_seconds = max(0.0, self._clock() - stat.st_mtime)
        last_time = datetime.fromtimestamp(stat.st_mtime).strftime("%H:%M")
        age_text = _format_age(age_seconds)
        if age_seconds >= self._stale_warn_minutes * 60:
            code = STATUS_STALE
            message = (
                f"文件：{name}（最后保存 {last_time}，{age_text}）"
                " · 建议在 WPS 中 Ctrl+S"
            )
        else:
            code = STATUS_OK
            message = f"文件：{name}（最后保存 {last_time}，{age_text}）"
        self._emit_state(
            DocxWatchState(
                code=code,
                message=message,
                path=path,
                last_mtime=stat.st_mtime,
                chars=self._last_chars,
            )
        )

    # ------------------------------------------------------------------
    # 回调
    # ------------------------------------------------------------------
    def _emit_state(self, state: DocxWatchState) -> None:
        key = (
            state.code,
            state.message,
            state.path,
            state.last_mtime,
            state.chars,
        )
        with self._state_lock:
            if key == self._last_state_key:
                return
            self._last_state_key = key
        if state.code == STATUS_ERROR:
            self.logger.warning("文件监视状态：%s", state.message)
        else:
            self.logger.info("文件监视状态：%s", state.message)
        try:
            self.on_state(state)
        except Exception:
            self.logger.exception("文件监视状态回调失败")

    def _emit_snapshot(self, snapshot: DocxWatchSnapshot) -> None:
        try:
            self.on_snapshot(snapshot)
        except Exception:
            self.logger.exception("文件监视快照回调失败")

    def _run(self) -> None:
        while not self._stop_event.is_set():
            try:
                self.poll_once()
            except Exception:
                self.logger.exception("文件监视循环出现未预期异常")
            self._stop_event.wait(self._poll_interval_seconds)
