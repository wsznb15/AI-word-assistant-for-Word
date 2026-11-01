"""Word 后台同步的离线测试（不需要安装/打开 Word）。"""

from __future__ import annotations

import logging
import threading
import unittest

from paper_assistant.utils import now_iso, sha256_text
from paper_assistant.word import clean_word_text
from paper_assistant.word_sync import (
    STATUS_LOCKED,
    STATUS_PAUSED,
    STATUS_WAITING_WORD,
    WordDocumentSnapshot,
    WordSyncMonitor,
    WordSyncReadResult,
    WordSyncState,
    normalize_document_key,
)


def quiet_logger() -> logging.Logger:
    logger = logging.getLogger(f"word-sync-test-{id(object())}")
    logger.handlers.clear()
    logger.addHandler(logging.NullHandler())
    logger.propagate = False
    logger.setLevel(logging.CRITICAL)
    return logger


def make_snapshot(key: str, name: str, text: str) -> WordDocumentSnapshot:
    return WordDocumentSnapshot(
        document_key=normalize_document_key(key),
        full_name=key,
        name=name,
        text=text,
        text_hash=sha256_text(text),
        captured_at=now_iso(),
    )


def locked_result(key: str, name: str, text: str) -> WordSyncReadResult:
    key = normalize_document_key(key)
    snapshot = make_snapshot(key, name, text)
    return WordSyncReadResult(
        state=WordSyncState(
            code=STATUS_LOCKED,
            message=f"已锁定：{name}",
            document_name=name,
            document_key=key,
        ),
        locked_key=key,
        snapshot=snapshot,
    )


class FakeReader:
    """记录每次收到的锁定键，并依次返回预设结果。"""

    def __init__(self, results: list[WordSyncReadResult]) -> None:
        self.results = list(results)
        self.received_keys: list[str | None] = []

    def __call__(self, locked_key: str | None) -> WordSyncReadResult:
        self.received_keys.append(locked_key)
        if not self.results:
            return WordSyncReadResult(
                state=WordSyncState(
                    code=STATUS_WAITING_WORD,
                    message="等待 Word",
                ),
                locked_key=locked_key,
            )
        return self.results.pop(0)


class WordSyncMonitorTests(unittest.TestCase):
    def test_lock_dedupe_and_relock(self) -> None:
        key_a = r"C:\papers\A.docx"
        key_b = r"C:\papers\B.docx"
        reader = FakeReader(
            [
                locked_result(key_a, "A.docx", "第一版"),
                locked_result(key_a, "A.docx", "第一版"),
                locked_result(key_a, "A.docx", "第二版"),
                locked_result(key_a, "A.docx", "第二版"),
                locked_result(key_b, "B.docx", "另一篇"),
            ]
        )
        snapshots: list[WordDocumentSnapshot] = []
        states: list[WordSyncState] = []
        monitor = WordSyncMonitor(
            poll_interval_ms=20,
            reader=reader,
            on_snapshot=snapshots.append,
            on_state=states.append,
            logger=quiet_logger(),
        )

        monitor.poll_once()
        self.assertEqual(monitor.locked_key, normalize_document_key(key_a))
        self.assertEqual(len(snapshots), 1)
        self.assertEqual(states[-1].code, STATUS_LOCKED)

        monitor.poll_once()  # 完全相同的内容应去重
        self.assertEqual(len(snapshots), 1)

        monitor.poll_once()  # 内容变化
        self.assertEqual(len(snapshots), 2)
        self.assertEqual(snapshots[-1].text, "第二版")

        monitor.poll_once()  # 与上一轮相同，继续去重
        self.assertEqual(len(snapshots), 2)

        # 锁定后 reader 应始终收到 A 的 key，而不是跟随活动文档。
        self.assertEqual(reader.received_keys[1], normalize_document_key(key_a))

        monitor.relock()
        self.assertIsNone(monitor.locked_key)
        monitor.poll_once()
        self.assertIsNone(reader.received_keys[-1])  # relock 后重新读取 ActiveDocument
        self.assertEqual(monitor.locked_key, normalize_document_key(key_b))
        self.assertEqual(snapshots[-1].document_key, normalize_document_key(key_b))

    def test_paused_state_emitted_once(self) -> None:
        key = normalize_document_key(r"C:\papers\A.docx")
        paused = WordSyncReadResult(
            state=WordSyncState(
                code=STATUS_PAUSED,
                message="锁定的 Word 文档已关闭",
                document_key=key,
            ),
            locked_key=key,
        )
        reader = FakeReader([locked_result(key, "A.docx", "正文"), paused, paused])
        states: list[WordSyncState] = []
        snapshots: list[WordDocumentSnapshot] = []
        monitor = WordSyncMonitor(
            poll_interval_ms=20,
            reader=reader,
            on_snapshot=snapshots.append,
            on_state=states.append,
            logger=quiet_logger(),
        )
        monitor.poll_once()
        monitor.poll_once()
        paused_events = [s for s in states if s.code == STATUS_PAUSED]
        self.assertEqual(len(paused_events), 1)
        monitor.poll_once()
        self.assertEqual(
            len([s for s in states if s.code == STATUS_PAUSED]), 1
        )
        self.assertEqual(monitor.locked_key, key)

    def test_unexpected_reader_exception_is_contained(self) -> None:
        def broken_reader(_locked_key: str | None) -> WordSyncReadResult:
            raise RuntimeError("模拟 COM 崩溃")

        states: list[WordSyncState] = []
        monitor = WordSyncMonitor(
            poll_interval_ms=20,
            reader=broken_reader,
            on_snapshot=lambda _snapshot: None,
            on_state=states.append,
            logger=quiet_logger(),
        )
        monitor.poll_once()
        monitor.poll_once()
        self.assertEqual(len(states), 1)
        self.assertIn("模拟 COM 崩溃", states[0].message)

    def test_thread_stop_and_interval(self) -> None:
        stop_seen = threading.Event()

        def reader(locked_key: str | None) -> WordSyncReadResult:
            stop_seen.set()
            return WordSyncReadResult(
                state=WordSyncState(
                    code=STATUS_WAITING_WORD, message="等待 Word"
                ),
                locked_key=locked_key,
            )

        monitor = WordSyncMonitor(
            poll_interval_ms=20,
            reader=reader,
            on_snapshot=lambda _snapshot: None,
            on_state=lambda _state: None,
            logger=quiet_logger(),
        )
        monitor.set_interval_ms(30)
        monitor.start()
        self.assertTrue(stop_seen.wait(1.0))
        monitor.stop()
        self.assertFalse(monitor.is_running)


class WordTextTests(unittest.TestCase):
    def test_clean_control_characters(self) -> None:
        self.assertEqual(
            clean_word_text("第一段\r第二段\x07单元格\x0b换行"),
            "第一段\n第二段\t单元格\n换行",
        )

    def test_normalize_document_key(self) -> None:
        self.assertEqual(
            normalize_document_key(r"C:\Papers\A.DOCX"),
            normalize_document_key(r"c:\papers\a.docx"),
        )


if __name__ == "__main__":
    unittest.main()
