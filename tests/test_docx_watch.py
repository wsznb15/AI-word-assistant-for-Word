"""文件监视与 DOCX 文本提取的离线测试（不依赖 Office）。"""

from __future__ import annotations

import io
import logging
import os
import tempfile
import threading
import time
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

from docx import Document

from paper_assistant.config import AppConfig
from paper_assistant.docx_text import (
    DocxTextError,
    read_text_from_bytes,
    read_text_from_path,
)
from paper_assistant.docx_watch import (
    STATUS_ERROR,
    STATUS_OK,
    STATUS_PAUSED,
    STATUS_STALE,
    DocxWatchMonitor,
    DocxWatchSnapshot,
    find_open_docx,
    validate_docx_watch_path,
)
from paper_assistant.storage import read_docx_text


def quiet_logger() -> logging.Logger:
    logger = logging.getLogger(f"docx-watch-test-{id(object())}")
    logger.handlers.clear()
    logger.addHandler(logging.NullHandler())
    logger.propagate = False
    logger.setLevel(logging.CRITICAL)
    return logger


def write_docx(
    path: Path,
    paragraphs: list[str] | str,
    table: list[list[str]] | None = None,
) -> None:
    if isinstance(paragraphs, str):
        paragraphs = [paragraphs]
    document = Document()
    for text in paragraphs:
        document.add_paragraph(text)
    if table:
        rows = len(table)
        cols = max(len(row) for row in table)
        doc_table = document.add_table(rows=rows, cols=cols)
        for row_index, row in enumerate(table):
            for col_index, value in enumerate(row):
                doc_table.cell(row_index, col_index).text = value
    document.save(str(path))


class FakeReader:
    """按预设文本返回；可切换为抛异常，并记录调用次数。"""

    def __init__(self, text: str = "第一版", error: Exception | None = None) -> None:
        self.text = text
        self.error = error
        self.calls = 0

    def __call__(self, _path: str) -> str:
        self.calls += 1
        if self.error is not None:
            raise self.error
        return self.text


class Collector:
    def __init__(self) -> None:
        self.snapshots: list[DocxWatchSnapshot] = []
        self.states = []

    def on_snapshot(self, snapshot: DocxWatchSnapshot) -> None:
        self.snapshots.append(snapshot)

    def on_state(self, state) -> None:
        self.states.append(state)


def make_monitor(
    path: Path,
    *,
    reader=None,
    forbidden_dir: Path | None = None,
    allow_wps: bool = False,
    stale_warn_minutes: int = 10,
    clock=None,
) -> tuple[DocxWatchMonitor, Collector, FakeReader | None]:
    collector = Collector()
    monitor = DocxWatchMonitor(
        poll_interval_ms=500,
        stale_warn_minutes=stale_warn_minutes,
        on_snapshot=collector.on_snapshot,
        on_state=collector.on_state,
        reader=reader,
        forbidden_dir=forbidden_dir,
        allow_wps=allow_wps,
        retry_delays_ms=(0, 0, 0),
        clock=clock,
        logger=quiet_logger(),
    )
    if not monitor.set_path(path):
        raise AssertionError("测试路径应通过校验")
    return monitor, collector, reader


def bump_mtime(path: Path) -> None:
    """把 mtime 往后推 1 秒，确保 stat 门控认为文件发生了变化。"""
    stat = path.stat()
    os.utime(
        path,
        ns=(stat.st_atime_ns, stat.st_mtime_ns + 1_000_000_000),
    )


class DocxTextTests(unittest.TestCase):
    def test_paragraphs_and_table_match_storage(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "sample.docx"
            write_docx(
                path,
                ["第一段", "第二段"],
                [["A", "B"], ["C", "D"]],
            )

            expected = "第一段\n第二段\nA\tB\nC\tD"
            self.assertEqual(read_text_from_path(path), expected)
            self.assertEqual(read_text_from_bytes(path.read_bytes()), expected)
            # 与现有 storage.read_docx_text 的输出口径保持一致。
            self.assertEqual(read_text_from_path(path), read_docx_text(path))

    def test_xml_fallback_for_non_standard_package(self) -> None:
        xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>回退段落</w:t></w:r></w:p>
    <w:p><w:r><w:t>带</w:t><w:tab/><w:t>制表符</w:t></w:r></w:p>
    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:r><w:t>甲</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>乙</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
  </w:body>
</w:document>
"""
        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, "w") as archive:
            archive.writestr("word/document.xml", xml.encode("utf-8"))

        # 没有 [Content_Types].xml，python-docx 会失败，自动走 XML 回退。
        text = read_text_from_bytes(buffer.getvalue())
        self.assertEqual(text, "回退段落\n带\t制表符\n甲\t乙")

    def test_invalid_bytes_raise_docx_error(self) -> None:
        with self.assertRaises(DocxTextError):
            read_text_from_bytes(b"this is not a zip package")


class DocxWatchMonitorTests(unittest.TestCase):
    def test_first_load_dedupe_and_change(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "论文.docx"
            write_docx(path, ["第一版"])
            reader = FakeReader("第一版")
            monitor, collector, _ = make_monitor(path, reader=reader)

            monitor.poll_once()
            self.assertEqual(len(collector.snapshots), 1)
            self.assertEqual(collector.snapshots[0].text, "第一版")
            self.assertEqual(collector.snapshots[0].name, "论文.docx")
            self.assertEqual(collector.states[-1].code, STATUS_OK)
            self.assertEqual(collector.states[-1].chars, 3)

            monitor.poll_once()  # 无变化：不重复读、不重复发快照
            self.assertEqual(len(collector.snapshots), 1)
            self.assertEqual(reader.calls, 1)

            reader.text = "第二版"
            bump_mtime(path)
            monitor.poll_once()
            self.assertEqual(len(collector.snapshots), 2)
            self.assertEqual(collector.snapshots[-1].text, "第二版")
            self.assertEqual(reader.calls, 2)

    def test_delete_pauses_and_reappear_resumes(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "论文.docx"
            write_docx(path, ["原文"])
            reader = FakeReader("原文")
            monitor, collector, _ = make_monitor(path, reader=reader)
            monitor.poll_once()
            self.assertEqual(len(collector.snapshots), 1)

            path.unlink()
            monitor.poll_once()
            self.assertEqual(collector.states[-1].code, STATUS_PAUSED)
            self.assertEqual(len(collector.snapshots), 1)  # 不清空/不误发

            reader.text = "恢复后的内容"
            write_docx(path, ["恢复后的内容"])
            monitor.poll_once()
            self.assertEqual(collector.states[-1].code, STATUS_OK)
            self.assertEqual(collector.snapshots[-1].text, "恢复后的内容")

    def test_rename_marks_paused(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "论文.docx"
            write_docx(path, ["正文"])
            reader = FakeReader("正文")
            monitor, collector, _ = make_monitor(path, reader=reader)
            monitor.poll_once()

            renamed = path.with_name("改名后.docx")
            os.rename(path, renamed)
            monitor.poll_once()
            self.assertEqual(collector.states[-1].code, STATUS_PAUSED)
            self.assertIn("不存在", collector.states[-1].message)

    def test_truncated_file_keeps_last_snapshot(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "论文.docx"
            write_docx(path, ["正常内容"])
            monitor, collector, _ = make_monitor(path)  # 使用真实 reader
            monitor.poll_once()
            self.assertEqual(len(collector.snapshots), 1)

            path.write_bytes(b"PK\x03\x04broken")
            monitor.poll_once()
            self.assertEqual(collector.states[-1].code, STATUS_ERROR)
            self.assertIn("被占用", collector.states[-1].message)
            self.assertEqual(len(collector.snapshots), 1)

    def test_permission_error_retries_three_times(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "论文.docx"
            write_docx(path, ["正文"])
            reader = FakeReader(error=PermissionError("locked"))
            monitor, collector, _ = make_monitor(path, reader=reader)

            monitor.poll_once()
            self.assertEqual(collector.states[-1].code, STATUS_ERROR)
            # 首次读取 + 3 次重试
            self.assertEqual(reader.calls, 4)
            self.assertEqual(collector.snapshots, [])

    def test_permission_error_from_real_reader(self) -> None:
        """默认读取路径也必须走重试，而不是只对注入的 reader 生效。"""
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "论文.docx"
            write_docx(path, ["正文"])
            monitor, collector, _ = make_monitor(path)  # 使用真实 reader

            with patch.object(
                Path, "read_bytes", side_effect=PermissionError("locked")
            ):
                monitor.poll_once()

            self.assertEqual(collector.states[-1].code, STATUS_ERROR)
            self.assertIn("被占用", collector.states[-1].message)
            self.assertEqual(collector.snapshots, [])

    def test_rejects_temp_non_docx_and_data_dir(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            data_dir = root / "data"
            data_dir.mkdir()
            inside = data_dir / "current.docx"
            write_docx(inside, ["数据目录内的稿子"])
            temp_file = root / "~$论文.docx"
            write_docx(temp_file, ["临时文件"])
            text_file = root / "notes.txt"
            text_file.write_text("不是 docx", encoding="utf-8")
            valid = root / "论文.docx"
            write_docx(valid, ["正常"])

            monitor = DocxWatchMonitor(
                on_snapshot=lambda _snapshot: None,
                on_state=lambda _state: None,
                forbidden_dir=data_dir,
                retry_delays_ms=(0, 0, 0),
                logger=quiet_logger(),
            )
            self.assertFalse(monitor.set_path(temp_file))
            self.assertFalse(monitor.set_path(text_file))
            self.assertFalse(monitor.set_path(inside))
            self.assertTrue(monitor.set_path(valid))

            self.assertIn(
                "数据目录",
                validate_docx_watch_path(inside, forbidden_dir=data_dir),
            )
            self.assertIn(
                "~$", validate_docx_watch_path(temp_file)
            )
            self.assertIn(
                "只支持", validate_docx_watch_path(text_file)
            )
            self.assertEqual(
                validate_docx_watch_path(valid, forbidden_dir=data_dir), ""
            )

    def test_stale_state_uses_mtime(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "论文.docx"
            write_docx(path, ["正文"])
            now = time.time()
            os.utime(path, (now - 120, now - 120))
            reader = FakeReader("正文")
            monitor, collector, _ = make_monitor(
                path,
                reader=reader,
                stale_warn_minutes=1,
                clock=lambda: now,
            )
            monitor.poll_once()
            self.assertEqual(collector.states[-1].code, STATUS_STALE)
            self.assertIn("建议在 WPS 中 Ctrl+S", collector.states[-1].message)

    def test_set_path_resets_dedupe(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            first = Path(temp_dir) / "A.docx"
            second = Path(temp_dir) / "B.docx"
            write_docx(first, ["A"])
            write_docx(second, ["B"])
            reader = FakeReader("同样的文本")
            monitor, collector, _ = make_monitor(first, reader=reader)
            monitor.poll_once()
            self.assertEqual(len(collector.snapshots), 1)

            self.assertTrue(monitor.set_path(second))
            monitor.poll_once()
            self.assertEqual(len(collector.snapshots), 2)
            self.assertEqual(collector.snapshots[-1].name, "B.docx")

    def test_thread_start_stop(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "论文.docx"
            write_docx(path, ["正文"])
            seen = threading.Event()

            def reader(_path: str) -> str:
                seen.set()
                return "正文"

            monitor = DocxWatchMonitor(
                poll_interval_ms=500,
                on_snapshot=lambda _snapshot: None,
                on_state=lambda _state: None,
                reader=reader,
                retry_delays_ms=(0, 0, 0),
                logger=quiet_logger(),
            )
            self.assertTrue(monitor.set_path(path))
            monitor.set_interval_ms(100)  # 会自动收敛到 500ms
            monitor.start()
            self.assertTrue(seen.wait(1.0))
            monitor.stop()
            self.assertFalse(monitor.is_running)


class FindOpenDocxTests(unittest.TestCase):
    def test_long_name_lock_with_two_char_replacement(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            docx = root / "示例文档.docx"
            write_docx(docx, "正文")
            (root / ("~$" + docx.name[2:])).write_bytes(b"")
            self.assertEqual(find_open_docx([root]), docx)

    def test_short_name_full_lock_fallback(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            docx = root / "ab.docx"
            write_docx(docx, "正文")
            (root / "~$ab.docx").write_bytes(b"")
            self.assertEqual(find_open_docx([root]), docx)

    def test_multiple_locks_choose_newest(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            # 文件名前两个字符会被 ~$ 规则替换，测试名必须保证剩余部分不同，
            # 否则两个文档会共用同一个 owner 锁文件。
            first = root / "第一篇A.docx"
            second = root / "第二篇B.docx"
            write_docx(first, "一")
            write_docx(second, "二")
            lock_first = root / ("~$" + first.name[2:])
            lock_second = root / ("~$" + second.name[2:])
            lock_first.write_bytes(b"")
            lock_second.write_bytes(b"")
            now = time.time()
            os.utime(lock_first, (now, now))
            os.utime(lock_second, (now + 10, now + 10))
            self.assertEqual(find_open_docx([root]), second)

    def test_no_lock_returns_none(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            write_docx(root / "没有打开的.docx", "正文")
            self.assertIsNone(find_open_docx([root]))

    def test_unrelated_lock_is_ignored(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            write_docx(root / "目标.docx", "正文")
            (root / "~$完全无关.docx").write_bytes(b"")
            self.assertIsNone(find_open_docx([root]))

    def test_wps_only_when_allowed(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            wps = root / "WPS原生文稿.wps"
            write_docx(wps, "正文")
            (root / ("~$" + wps.name[2:])).write_bytes(b"")
            self.assertIsNone(find_open_docx([root]))
            self.assertEqual(find_open_docx([root], allow_wps=True), wps)


class WpsNativeWatchTests(unittest.TestCase):
    def test_wps_rejected_without_flag(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "文稿.wps"
            write_docx(path, "正文")
            collector = Collector()
            monitor = DocxWatchMonitor(
                on_snapshot=collector.on_snapshot,
                on_state=collector.on_state,
                retry_delays_ms=(0, 0, 0),
                logger=quiet_logger(),
            )
            self.assertFalse(monitor.set_path(path))
            self.assertEqual(collector.states[-1].code, STATUS_ERROR)
            self.assertIn(".wps", collector.states[-1].message)

    def test_docx_zip_wps_is_read_when_allowed(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "WPS原生文稿.wps"
            write_docx(path, "WPS 正文")
            monitor, collector, _ = make_monitor(path, allow_wps=True)
            monitor.poll_once()
            self.assertEqual(collector.snapshots[-1].text, "WPS 正文")
            self.assertEqual(collector.states[-1].code, STATUS_OK)

    def test_binary_wps_shows_actionable_error(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "疑似二进制.wps"
            path.write_bytes(b"not a zip package")
            monitor, collector, _ = make_monitor(path, allow_wps=True)
            monitor.poll_once()
            self.assertEqual(collector.states[-1].code, STATUS_ERROR)
            self.assertIn("另存为 .docx", collector.states[-1].message)


class DocxWatchConfigTests(unittest.TestCase):
    def test_defaults_and_roundtrip(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            config_path = Path(temp_dir) / "config.ini"
            config = AppConfig(config_path=config_path)
            self.assertFalse(config.doc_watch_enabled)
            self.assertEqual(config.doc_watch_path, "")
            self.assertEqual(config.doc_watch_interval_ms, 2000)
            self.assertEqual(config.doc_watch_stale_warn_minutes, 10)
            config.save()

            text = config_path.read_text(encoding="utf-8-sig")
            self.assertIn("[doc_watch]", text)
            loaded = AppConfig.load(config_path)
            self.assertFalse(loaded.doc_watch_enabled)
            self.assertEqual(loaded.doc_watch_interval_ms, 2000)
            self.assertEqual(loaded.doc_watch_stale_warn_minutes, 10)

    def test_invalid_values_are_clamped_or_cleared(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            config_path = Path(temp_dir) / "config.ini"
            config_path.write_text(
                """
[app]
data_dir = data
[doc_watch]
enabled = true
path = not_a_docx.txt
interval_ms = 1
stale_warn_minutes = 0
""".strip(),
                encoding="utf-8",
            )
            loaded = AppConfig.load(config_path)
            self.assertEqual(loaded.doc_watch_interval_ms, 500)
            self.assertEqual(loaded.doc_watch_stale_warn_minutes, 1)
            self.assertEqual(loaded.doc_watch_path, "")
            self.assertTrue(any("docx" in issue.lower() or ".docx" in issue for issue in loaded.issues))

    def test_data_dir_path_is_rejected(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            config = AppConfig(
                config_path=root / "config.ini",
                data_dir="data",
                doc_watch_path=str(root / "data" / "current.docx"),
            )
            config.validate()
            self.assertEqual(config.doc_watch_path, "")
            self.assertTrue(any("数据目录" in issue for issue in config.issues))

    def test_wps_native_default_off_and_roundtrip(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            config_path = Path(temp_dir) / "config.ini"
            config = AppConfig(config_path=config_path)
            self.assertFalse(config.wps_native_enabled)
            config.wps_native_enabled = True
            config.save()
            text = config_path.read_text(encoding="utf-8-sig")
            self.assertIn("wps_native_enabled = true", text)
            loaded = AppConfig.load(config_path)
            self.assertTrue(loaded.wps_native_enabled)

    def test_wps_path_requires_native_flag(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            wps_path = str(root / "文稿.wps")

            without_flag = AppConfig(
                config_path=root / "a.ini",
                data_dir="data",
                doc_watch_path=wps_path,
            )
            without_flag.validate()
            self.assertEqual(without_flag.doc_watch_path, "")
            self.assertTrue(any(".wps" in issue for issue in without_flag.issues))

            with_flag = AppConfig(
                config_path=root / "b.ini",
                data_dir="data",
                doc_watch_path=wps_path,
                wps_native_enabled=True,
            )
            with_flag.validate()
            self.assertEqual(with_flag.doc_watch_path, wps_path)


if __name__ == "__main__":
    unittest.main()
