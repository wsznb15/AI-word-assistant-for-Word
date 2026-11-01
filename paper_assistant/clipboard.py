"""剪贴板监听模块。

工作方式：
- 使用 Tk 的 ``after`` 定时器轮询剪贴板，不额外引入 pyperclip；
- 只读取文本；图片、文件等非文本内容会被静默忽略；
- 启动时记录当前剪贴板内容，不立即导入，避免把启动前的无关内容
  误采集进论文；
- 程序自己写入剪贴板（例如复制 AI 结果）时调用 ``mark_processed``，
  防止被误判为新论文内容。

注意：剪贴板监听是全局的，复制非论文内容也会被识别。GUI 提供了
“监听剪贴板”开关，复制其他资料前可临时暂停。
"""

from __future__ import annotations

import logging
from collections.abc import Callable
from typing import Any

from .utils import normalize_newlines, text_for_compare_hash


class ClipboardMonitor:
    """基于 Tk 事件循环的剪贴板轮询器。"""

    def __init__(
        self,
        root: Any,
        on_new_text: Callable[[str], None],
        *,
        interval_ms: int = 800,
        min_chars: int = 3,
        logger: logging.Logger | None = None,
        clipboard_getter: Callable[[], str] | None = None,
    ) -> None:
        self.root = root
        self.on_new_text = on_new_text
        self.interval_ms = max(200, int(interval_ms))
        self.min_chars = max(1, int(min_chars))
        self.logger = logger or logging.getLogger("paper_assistant")
        self._clipboard_getter = clipboard_getter or self._default_getter
        self._after_id: str | None = None
        self._running = False
        self._enabled = True
        self._last_hash: str | None = None

    def _default_getter(self) -> str:
        """从 Tk 剪贴板读取文本。"""
        try:
            return self.root.clipboard_get()
        except Exception:
            # 剪贴板为空、内容不是文本或窗口正在销毁时，Tk 会抛 TclError。
            # 这种情况非常常见，不写错误日志。
            return ""

    def start(self, skip_current: bool = True) -> None:
        """启动轮询。重复调用不会创建多个定时器。"""
        if self._running:
            return
        self._running = True
        if skip_current:
            current = self._read_clipboard_text()
            self._last_hash = text_for_compare_hash(current) if current else None
        self.logger.info("剪贴板监听已启动，轮询间隔 %d ms", self.interval_ms)
        self._schedule_next()

    def stop(self) -> None:
        """停止轮询并取消挂起的 after 回调。"""
        self._running = False
        if self._after_id is not None:
            try:
                self.root.after_cancel(self._after_id)
            except Exception:
                pass
            self._after_id = None
        self.logger.info("剪贴板监听已停止")

    def set_enabled(self, enabled: bool) -> None:
        """暂停/恢复监听；暂停期间仍会更新“最后内容”以防恢复后重复导入。"""
        self._enabled = bool(enabled)
        if self._enabled:
            current = self._read_clipboard_text()
            if current:
                self._last_hash = text_for_compare_hash(current)
        self.logger.info("剪贴板监听%s", "已恢复" if self._enabled else "已暂停")

    @property
    def enabled(self) -> bool:
        return self._enabled

    def mark_processed(self, text: str) -> None:
        """标记一段内容已经处理，避免程序自己的复制行为触发导入。"""
        normalized = normalize_newlines(text or "").strip()
        if normalized:
            self._last_hash = text_for_compare_hash(normalized)

    def _read_clipboard_text(self) -> str:
        """读取并规范剪贴板文本，忽略空内容。"""
        try:
            raw = self._clipboard_getter() or ""
        except Exception as exc:
            self.logger.debug("读取剪贴板失败：%s", exc)
            return ""
        if not isinstance(raw, str):
            return ""
        # 某些 Windows 程序会复制带 NUL 的文本；去掉后再比较。
        normalized = normalize_newlines(raw).replace("\x00", "").strip()
        return normalized

    def _schedule_next(self) -> None:
        if not self._running:
            return
        try:
            self._after_id = self.root.after(self.interval_ms, self._poll_once)
        except Exception:
            # 主窗口已销毁，结束轮询。
            self._running = False
            self._after_id = None

    def _poll_once(self) -> None:
        """定时器回调：读取 -> 判重 -> 交给 GUI。"""
        self._after_id = None
        try:
            if self._enabled:
                text = self._read_clipboard_text()
                if text:
                    content_hash = text_for_compare_hash(text)
                    if content_hash != self._last_hash:
                        self._last_hash = content_hash
                        if len(text) >= self.min_chars:
                            try:
                                self.on_new_text(text)
                            except Exception:
                                # GUI 回调失败不能终止监听；记录完整堆栈供排查。
                                self.logger.exception("处理剪贴板新内容时出错")
                        else:
                            self.logger.debug(
                                "忽略过短的剪贴板文本（%d 字符）", len(text)
                            )
        finally:
            self._schedule_next()
