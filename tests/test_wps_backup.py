"""WPS 本地备份快照读取的离线测试（不依赖真实 WPS）。"""

from __future__ import annotations

import logging
import tempfile
import unittest
import zipfile
from datetime import datetime
from pathlib import Path

from docx import Document

from paper_assistant.config import AppConfig
from paper_assistant.wps_backup import (
    WpsBackupSnapshot,
    WpsBackupWatcher,
    find_latest_backup,
    parse_backup_filename,
    read_backup_text,
)

DIGEST = "A" * 32


def quiet_logger() -> logging.Logger:
    logger = logging.getLogger(f"wps-backup-test-{id(object())}")
    logger.handlers.clear()
    logger.addHandler(logging.NullHandler())
    logger.propagate = False
    logger.setLevel(logging.CRITICAL)
    return logger


def write_docx(path: Path, text: str) -> None:
    document = Document()
    document.add_paragraph(text)
    document.save(str(path))


def stamp_at(value: str, ms: int = 0) -> str:
    parsed = datetime.strptime(value, "%Y-%m-%d %H:%M:%S")
    return parsed.strftime("%Y%m%d%H%M%S") + f"{ms:03d}"


def make_backup(
    backup_dir: Path,
    target_name: str,
    text: str,
    stamp: str,
    *,
    digest: str = DIGEST,
) -> Path:
    path = backup_dir / f"{target_name}.{digest}.{stamp}.wps"
    write_docx(path, text)
    return path


def make_macro_enabled(source: Path, destination: Path) -> None:
    """把普通 docx 的主内容类型改成 macroEnabled，构造宏文档包。"""
    with zipfile.ZipFile(source) as archive_in, zipfile.ZipFile(
        destination, "w"
    ) as archive_out:
        for item in archive_in.infolist():
            data = archive_in.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = data.replace(
                    b"application/vnd.openxmlformats-officedocument."
                    b"wordprocessingml.document.main+xml",
                    b"application/vnd.ms-word.document.macroEnabled.main+xml",
                )
            archive_out.writestr(item, data)


class WpsBackupFilenameTests(unittest.TestCase):
    def test_parse_valid_and_invalid_names(self) -> None:
        name = "论文.docx." + DIGEST + ".20261203100500000.wps"
        self.assertEqual(
            parse_backup_filename(name),
            ("论文.docx", DIGEST, "20261203100500000"),
        )
        self.assertIsNone(parse_backup_filename("论文.docx.20261203100500000.wps"))
        self.assertIsNone(parse_backup_filename("论文.docx." + DIGEST + ".123.wps"))
        self.assertIsNone(
            parse_backup_filename(
                "论文.docx." + DIGEST + ".20261303100500000.wps"
            )
        )
        self.assertIsNone(parse_backup_filename("论文.docx." + DIGEST + ".20261203100500000.tmp"))


class WpsBackupScanTests(unittest.TestCase):
    def test_matching_only_and_latest(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            backup_dir = root / "backup"
            backup_dir.mkdir()
            target = root / "论文.docx"
            write_docx(target, "磁盘内容")

            old = make_backup(
                backup_dir, "论文.docx", "旧草稿", stamp_at("2026-12-03 10:00:00")
            )
            new = make_backup(
                backup_dir, "论文.docx", "新草稿", stamp_at("2026-12-03 10:05:00")
            )
            make_backup(
                backup_dir,
                "另一篇.docx",
                "干扰项",
                stamp_at("2026-12-03 11:00:00"),
            )

            latest = find_latest_backup(target, backup_dir=backup_dir)
            self.assertIsNotNone(latest)
            assert latest is not None
            self.assertEqual(latest.path, new)
            self.assertEqual(latest.document_name, "论文.docx")
            self.assertEqual(read_backup_text(latest), "新草稿")
            self.assertEqual(latest.captured_at, "2026-12-03T10:05:00")
            self.assertNotEqual(latest.path, old)

    def test_missing_backup_dir(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            target = root / "论文.docx"
            write_docx(target, "正文")
            self.assertIsNone(
                find_latest_backup(
                    target, backup_dir=root / "not_exists", logger=quiet_logger()
                )
            )

    def test_corrupt_zip_is_skipped_then_recovers(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            backup_dir = root / "backup"
            backup_dir.mkdir()
            target = root / "论文.docx"
            write_docx(target, "磁盘内容")
            stamp = stamp_at("2026-12-03 10:00:00")
            broken = make_backup(backup_dir, "论文.docx", "占位", stamp)
            broken.write_bytes(b"PK\x03\x04broken")

            snapshots: list[WpsBackupSnapshot] = []
            watcher = WpsBackupWatcher(
                backup_dir=backup_dir,
                on_snapshot=snapshots.append,
                logger=quiet_logger(),
            )
            self.assertTrue(watcher.set_target(target))
            self.assertIsNone(watcher.poll_once())
            self.assertEqual(snapshots, [])

            # 同一个时间戳写完后应能重试成功（失败时不推进 last_stamp）。
            write_docx(broken, "修复后的草稿")
            recovered = watcher.poll_once()
            self.assertIsNotNone(recovered)
            assert recovered is not None
            self.assertEqual(recovered.text, "修复后的草稿")
            self.assertEqual(len(snapshots), 1)

    def test_macro_enabled_content_type(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            backup_dir = root / "backup"
            backup_dir.mkdir()
            target = root / "论文.docx"
            write_docx(target, "磁盘内容")

            source = root / "base.docx"
            write_docx(source, "宏文档内容")
            backup = backup_dir / (
                "论文.docx." + DIGEST + "." + stamp_at("2026-12-03 10:00:00") + ".wps"
            )
            make_macro_enabled(source, backup)

            latest = find_latest_backup(target, backup_dir=backup_dir)
            self.assertIsNotNone(latest)
            assert latest is not None
            self.assertEqual(read_backup_text(latest, logger=quiet_logger()), "宏文档内容")


class WpsBackupWatcherTests(unittest.TestCase):
    def test_reports_only_newer_and_hash_changed(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            backup_dir = root / "backup"
            backup_dir.mkdir()
            target = root / "论文.docx"
            write_docx(target, "磁盘内容")

            make_backup(
                backup_dir,
                "论文.docx",
                "第一版",
                stamp_at("2026-12-03 10:00:00"),
            )
            snapshots: list[WpsBackupSnapshot] = []
            watcher = WpsBackupWatcher(
                backup_dir=backup_dir,
                on_snapshot=snapshots.append,
                logger=quiet_logger(),
            )
            self.assertTrue(watcher.set_target(target))

            first = watcher.poll_once()
            self.assertIsNotNone(first)
            assert first is not None
            self.assertEqual(first.text, "第一版")
            self.assertEqual(first.document_name, "论文.docx")

            # 同一快照不重复上报
            self.assertIsNone(watcher.poll_once())

            second_path = make_backup(
                backup_dir,
                "论文.docx",
                "第二版",
                stamp_at("2026-12-03 10:05:00"),
            )
            second = watcher.poll_once()
            self.assertIsNotNone(second)
            assert second is not None
            self.assertEqual(second.text, "第二版")
            self.assertEqual(second.path, str(second_path))

            # 更新的时间戳但内容哈希相同：不重复上报
            make_backup(
                backup_dir,
                "论文.docx",
                "第二版",
                stamp_at("2026-12-03 10:06:00"),
            )
            self.assertIsNone(watcher.poll_once())

            # 再更新且内容变化：上报
            third = make_backup(
                backup_dir,
                "论文.docx",
                "第三版",
                stamp_at("2026-12-03 10:07:00"),
            )
            result = watcher.poll_once()
            self.assertIsNotNone(result)
            assert result is not None
            self.assertEqual(result.text, "第三版")
            self.assertEqual(result.path, str(third))
            self.assertGreater(result.captured_timestamp, 0)

            self.assertEqual([s.text for s in snapshots], ["第一版", "第二版", "第三版"])

    def test_no_backup_dir_does_not_raise(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            target = root / "论文.docx"
            write_docx(target, "正文")
            snapshots: list[WpsBackupSnapshot] = []
            watcher = WpsBackupWatcher(
                backup_dir=root / "missing",
                on_snapshot=snapshots.append,
                logger=quiet_logger(),
            )
            self.assertTrue(watcher.set_target(target))
            self.assertIsNone(watcher.poll_once())
            self.assertEqual(snapshots, [])

    def test_rejects_non_docx_target(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            watcher = WpsBackupWatcher(
                on_snapshot=lambda _snapshot: None,
                logger=quiet_logger(),
            )
            self.assertFalse(watcher.set_target(Path(temp_dir) / "x.txt"))

    def test_wps_target_requires_flag(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            target = root / "文稿.wps"
            write_docx(target, "正文")

            without_flag = WpsBackupWatcher(
                on_snapshot=lambda _snapshot: None,
                logger=quiet_logger(),
            )
            self.assertFalse(without_flag.set_target(target))

            with_flag = WpsBackupWatcher(
                on_snapshot=lambda _snapshot: None,
                allow_wps=True,
                logger=quiet_logger(),
            )
            self.assertTrue(with_flag.set_target(target))


class WpsBackupConfigTests(unittest.TestCase):
    def test_default_off_and_roundtrip(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            config_path = Path(temp_dir) / "config.ini"
            config = AppConfig(config_path=config_path)
            self.assertFalse(config.wps_backup_enabled)
            config.wps_backup_enabled = True
            config.save()

            text = config_path.read_text(encoding="utf-8-sig")
            self.assertIn("[doc_watch]", text)
            self.assertIn("wps_backup_enabled = true", text)

            loaded = AppConfig.load(config_path)
            self.assertTrue(loaded.wps_backup_enabled)

    def test_missing_section_defaults_off(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            config_path = Path(temp_dir) / "config.ini"
            config_path.write_text("[app]\ndata_dir = data\n", encoding="utf-8")
            loaded = AppConfig.load(config_path)
            self.assertFalse(loaded.wps_backup_enabled)


if __name__ == "__main__":
    unittest.main()
