"""Word 文档后台实时同步。

功能定位：
- 使用 Word COM 定时读取已经打开的 Word 文档正文；
- 首次连接时锁定一个文档，之后即使 Word 的活动文档切换，也继续读取原文档；
- 只读取，不调用 Save/Close，不修改 Word 文件；
- 通过回调把“纯数据”交给 GUI 线程，COM 对象不跨线程。

这个模块刻意不导入 tkinter，也不直接写论文文件。GUI 收到快照后再决定如何
镜像编辑区、写恢复快照、生成版本，从而把线程边界和文件写入集中在一个地方。

常见限制：
- Word 正文范围不包含页眉、页脚、脚注、批注、图片、公式等内容；
- Word 未运行、受保护视图、宏/模态框阻塞时可能暂时无法读取；
- 未保存文档另存为后 FullName 会变化，需要重新锁定。
"""

from __future__ import annotations

import logging
import os
import threading
from collections.abc import Callable
from dataclasses import dataclass

from .utils import now_iso, sha256_text
from .word import clean_word_text, is_com_supported

# 状态代码。GUI 根据代码选择图标/颜色，不依赖中文文本做逻辑判断。
STATUS_WAITING_WORD = "waiting_word"
STATUS_WAITING_DOCUMENT = "waiting_document"
STATUS_LOCKED = "locked"
STATUS_PAUSED = "paused"
STATUS_ERROR = "error"


class WordSyncError(RuntimeError):
    """Word 同步模块的可预期错误基类。"""


class WordDependencyError(WordSyncError):
    """缺少 pywin32 或当前平台不支持 COM。"""


class WordNotRunningError(WordSyncError):
    """没有连接到已运行的 Word。"""


class NoActiveWordDocumentError(WordSyncError):
    """Word 正在运行，但当前没有文档。"""


class LockedDocumentClosedError(WordSyncError):
    """锁定文档已经关闭或重命名。"""


def normalize_document_key(value: str) -> str:
    """规范化用于锁定文档的路径/名称。

    Windows 文件名大小写不敏感，因此使用 os.path.normcase；未保存文档的
    FullName 可能为空，此时调用方会回退到 Name（例如“文档1”）。
    """
    text = str(value or "").strip()
    if not text:
        return ""
    return os.path.normcase(os.path.normpath(text)).casefold()


@dataclass(frozen=True)
class WordDocumentSnapshot:
    """某一时刻从 Word 读取到的纯文本快照。"""

    document_key: str
    full_name: str
    name: str
    text: str
    text_hash: str
    captured_at: str


@dataclass(frozen=True)
class WordSyncState:
    """监控状态，用于界面显示。"""

    code: str
    message: str
    document_name: str = ""
    document_key: str = ""

    @property
    def is_problem(self) -> bool:
        return self.code in {STATUS_PAUSED, STATUS_ERROR}


@dataclass(frozen=True)
class WordSyncReadResult:
    """一次 Word 读取的结果。

    - state：当前连接/锁定状态；
    - locked_key：应继续锁定的文档标识；
    - snapshot：只有成功读到正文时才存在。
    """

    state: WordSyncState
    locked_key: str | None
    snapshot: WordDocumentSnapshot | None = None


def _document_identity(document: object) -> tuple[str, str, str]:
    """取得文档的锁定键、显示名和原始 FullName。

    FullName 对未保存文档可能为空，因此名称回退到 Name。属性访问失败时
    返回空键，由调用方决定是否视为错误。
    """
    full_name = ""
    name = ""
    try:
        full_name = str(getattr(document, "FullName", "") or "").strip()
    except Exception:
        full_name = ""
    try:
        name = str(getattr(document, "Name", "") or "").strip()
    except Exception:
        name = ""

    raw = full_name or name
    key = normalize_document_key(raw)
    display_name = name or full_name or "未命名 Word 文档"
    return key, display_name, full_name


def _read_word_document_once(
    locked_key: str | None,
) -> tuple[str, WordDocumentSnapshot]:
    """在已初始化的 COM 线程中读取锁定文档。

    本函数只由 read_locked_word_document() 调用；所有 COM 对象都在函数
    返回前释放。异常会在上层转换为状态结果。
    """
    if not is_com_supported():
        raise WordDependencyError("Word 后台同步仅支持 Windows。")

    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except ImportError as exc:
        raise WordDependencyError(
            "缺少 pywin32，无法启用 Word 后台同步。请执行：pip install pywin32"
        ) from exc

    initialized = False
    try:
        pythoncom.CoInitialize()
        initialized = True

        try:
            # 只连接已经运行的 Word，绝不启动新的 Word 进程。
            word = win32com.client.GetActiveObject("Word.Application")
        except Exception as exc:
            raise WordNotRunningError(
                "未检测到正在运行的 Word（或权限级别不一致）"
            ) from exc

        if locked_key is None:
            try:
                document = word.ActiveDocument
            except Exception as exc:
                raise NoActiveWordDocumentError(
                    "Word 当前没有打开的活动文档"
                ) from exc
            key, display_name, full_name = _document_identity(document)
            if not key:
                raise WordSyncError("无法取得 Word 文档名称。")
        else:
            document = None
            key = ""
            display_name = ""
            full_name = ""
            try:
                documents = word.Documents
                count = int(documents.Count)
            except Exception as exc:
                raise WordSyncError(f"无法枚举 Word 文档：{exc}") from exc

            for index in range(1, count + 1):
                try:
                    candidate = documents.Item(index)
                except Exception:
                    continue
                candidate_key, candidate_name, candidate_full = _document_identity(
                    candidate
                )
                if candidate_key == locked_key:
                    document = candidate
                    key = candidate_key
                    display_name = candidate_name
                    full_name = candidate_full
                    break
            if document is None:
                raise LockedDocumentClosedError(
                    "锁定的 Word 文档已关闭或被重命名，请重新锁定"
                )

        try:
            raw_text = document.Content.Text
        except Exception as exc:
            raise WordSyncError(
                "读取 Word 正文失败，文档可能受保护或 Word 正在忙"
            ) from exc

        if raw_text is None:
            raw_text = ""
        if not isinstance(raw_text, str):
            raise WordSyncError("Word 返回了无法识别的正文内容。")
        text = clean_word_text(raw_text)
        snapshot = WordDocumentSnapshot(
            document_key=key,
            full_name=full_name or key,
            name=display_name,
            text=text,
            text_hash=sha256_text(text),
            captured_at=now_iso(),
        )
        return key, snapshot
    finally:
        if initialized:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass


def read_locked_word_document(locked_key: str | None) -> WordSyncReadResult:
    """读取已锁定文档；首次传入 None 时锁定当前活动文档。

    所有预期错误都被转换为 ``WordSyncReadResult.state``，方便后台线程
    安静地重试。只有本函数中未预料的异常才会抛给监控线程的兜底逻辑。
    """
    try:
        key, snapshot = _read_word_document_once(locked_key)
        return WordSyncReadResult(
            state=WordSyncState(
                code=STATUS_LOCKED,
                message=f"已锁定：{snapshot.name}",
                document_name=snapshot.name,
                document_key=key,
            ),
            locked_key=key,
            snapshot=snapshot,
        )
    except WordNotRunningError as exc:
        return WordSyncReadResult(
            state=WordSyncState(
                code=STATUS_WAITING_WORD,
                message=str(exc),
                document_key=locked_key or "",
            ),
            locked_key=locked_key,
        )
    except NoActiveWordDocumentError as exc:
        return WordSyncReadResult(
            state=WordSyncState(
                code=STATUS_WAITING_DOCUMENT,
                message=str(exc),
                document_key=locked_key or "",
            ),
            locked_key=locked_key,
        )
    except LockedDocumentClosedError as exc:
        return WordSyncReadResult(
            state=WordSyncState(
                code=STATUS_PAUSED,
                message=str(exc),
                document_key=locked_key or "",
            ),
            locked_key=locked_key,
        )
    except WordDependencyError as exc:
        return WordSyncReadResult(
            state=WordSyncState(code=STATUS_ERROR, message=str(exc)),
            locked_key=locked_key,
        )
    except WordSyncError as exc:
        return WordSyncReadResult(
            state=WordSyncState(
                code=STATUS_ERROR,
                message=str(exc),
                document_key=locked_key or "",
            ),
            locked_key=locked_key,
        )
    except Exception as exc:
        # COM/RPC 的异常类型很多，这里统一兜底，后台线程不能因此退出。
        return WordSyncReadResult(
            state=WordSyncState(
                code=STATUS_ERROR,
                message=f"Word 读取失败：{exc}",
                document_key=locked_key or "",
            ),
            locked_key=locked_key,
        )


class WordSyncMonitor:
    """周期性读取 Word 的后台监控器。

    线程只调用注入的 reader，并把普通字符串/数据类通过回调交给 GUI。
    调用回调时不做 tkinter 操作；GUI 的回调应当只执行 queue.put()。

    为便于测试，除了 start()/stop() 外还提供 poll_once()，测试可以直接
    驱动一次轮询而不启动线程或安装 Word。
    """

    def __init__(
        self,
        *,
        poll_interval_ms: int = 2000,
        on_snapshot: Callable[[WordDocumentSnapshot], None],
        on_state: Callable[[WordSyncState], None],
        reader: Callable[[str | None], WordSyncReadResult] | None = None,
        logger: logging.Logger | None = None,
    ) -> None:
        self._poll_interval_seconds = max(0.5, poll_interval_ms / 1000.0)
        self.on_snapshot = on_snapshot
        self.on_state = on_state
        self.reader = reader or read_locked_word_document
        self.logger = logger or logging.getLogger("paper_assistant")

        self._stop_event = threading.Event()
        self._thread: threading.Thread | None = None
        self._state_lock = threading.RLock()
        self._locked_key: str | None = None
        self._last_snapshot_key: tuple[str, str] | None = None
        self._last_state_key: tuple[str, str, str] | None = None
        self._generation = 0

    @property
    def locked_key(self) -> str | None:
        with self._state_lock:
            return self._locked_key

    @property
    def is_running(self) -> bool:
        thread = self._thread
        return bool(thread and thread.is_alive())

    def start(self) -> None:
        """启动后台线程；重复调用不会创建第二个线程。"""
        if self.is_running:
            return
        self._stop_event.clear()
        self._thread = threading.Thread(
            target=self._run, name="word-sync", daemon=True
        )
        self._thread.start()
        self.logger.info(
            "Word 后台同步线程已启动（轮询 %.1f 秒）",
            self._poll_interval_seconds,
        )

    def stop(self, join_timeout: float = 1.5) -> None:
        """请求停止并短暂等待线程退出。

        Word COM 调用可能被模态框阻塞；线程是 daemon，不能因为 1.5 秒
        内没退出而阻止整个应用关闭。
        """
        self._stop_event.set()
        thread = self._thread
        if thread and thread.is_alive():
            thread.join(timeout=join_timeout)
        self._thread = None
        self.logger.info("Word 后台同步线程已停止")

    def set_interval_ms(self, poll_interval_ms: int) -> None:
        """更新轮询间隔；当前正在等待的一轮结束后生效。"""
        self._poll_interval_seconds = max(0.5, int(poll_interval_ms) / 1000.0)
        self.logger.info(
            "Word 后台轮询间隔已改为 %.1f 秒", self._poll_interval_seconds
        )

    def relock(self) -> None:
        """丢弃当前锁定目标，下一轮锁定 Word 当前活动文档。"""
        with self._state_lock:
            self._locked_key = None
            self._last_snapshot_key = None
            self._last_state_key = None
            self._generation += 1
        self.logger.info("Word 后台同步已请求重新锁定活动文档")

    def _emit_state(self, state: WordSyncState) -> None:
        key = (state.code, state.message, state.document_name)
        with self._state_lock:
            if key == self._last_state_key:
                return
            self._last_state_key = key
        if state.is_problem:
            self.logger.warning("Word 同步状态：%s", state.message)
        else:
            self.logger.info("Word 同步状态：%s", state.message)
        try:
            self.on_state(state)
        except Exception:
            self.logger.exception("Word 同步状态回调失败")

    def _emit_snapshot(self, snapshot: WordDocumentSnapshot) -> None:
        key = (snapshot.document_key, snapshot.text_hash)
        with self._state_lock:
            if key == self._last_snapshot_key:
                return
            self._last_snapshot_key = key
        try:
            self.on_snapshot(snapshot)
        except Exception:
            self.logger.exception("Word 快照回调失败")

    def poll_once(self) -> None:
        """执行一次轮询；线程循环和测试共用这个入口。"""
        with self._state_lock:
            locked_key = self._locked_key
            generation = self._generation

        try:
            result = self.reader(locked_key)
        except Exception as exc:
            self._emit_state(
                WordSyncState(
                    code=STATUS_ERROR,
                    message=f"Word 后台同步异常：{exc}",
                )
            )
            return

        # 如果读取期间用户点击了“重新锁定”，丢弃这一轮旧文档结果。
        with self._state_lock:
            if generation != self._generation:
                return
            if locked_key is None and result.locked_key:
                self._locked_key = result.locked_key
            self._locked_key = result.locked_key or self._locked_key

        self._emit_state(result.state)
        if result.snapshot is not None:
            self._emit_snapshot(result.snapshot)

    def _run(self) -> None:
        while not self._stop_event.is_set():
            try:
                self.poll_once()
            except Exception:
                self.logger.exception("Word 后台同步循环出现未预期异常")
            self._stop_event.wait(self._poll_interval_seconds)
