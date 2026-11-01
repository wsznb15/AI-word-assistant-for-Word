"""保存、版本与加密的集成测试（不访问网络）。"""

from __future__ import annotations

import importlib.util
import logging
import tempfile
import unittest
from pathlib import Path

from paper_assistant.config import AppConfig
from paper_assistant.crypto import CipherError, LocalCipher, MAGIC
from paper_assistant.storage import (
    StorageError,
    StorageManager,
    build_docx_bytes,
    read_docx_text,
)
from paper_assistant.versions import VersionError, VersionManager, VersionRecord


def quiet_logger() -> logging.Logger:
    logger = logging.getLogger(f"paper-assistant-test-{id(object())}")
    logger.handlers.clear()
    logger.addHandler(logging.NullHandler())
    logger.propagate = False
    logger.setLevel(logging.CRITICAL)
    return logger


def make_env(
    root: Path,
    *,
    save_docx: bool = False,
    encryption: bool = False,
    passphrase: str = "",
):
    config = AppConfig(
        config_path=root / "config.ini",
        data_dir=str(root / "data"),
        save_docx=save_docx,
        save_txt=True,
        save_json=True,
        encryption_enabled=encryption,
        encryption_passphrase=passphrase,
        max_versions=10,
    )
    config.validate()
    logger = quiet_logger()
    cipher = LocalCipher(encryption, passphrase)
    storage = StorageManager(config, cipher, logger)
    versions = VersionManager(config, cipher, logger)
    return config, cipher, storage, versions, logger


class StorageTests(unittest.TestCase):
    def test_save_load_backup_and_export(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            config, cipher, storage, versions, logger = make_env(root)
            text = "摘要\n这是摘要。\n\n1 引言\n这是引言。"
            result = storage.save_document(
                text,
                source="test",
                current_version_id="v-test",
                note="测试",
                previous_text="",
            )
            self.assertTrue(result.success)
            self.assertTrue(storage.current_txt.exists())
            self.assertTrue(storage.current_json.exists())
            self.assertIsNotNone(result.backup_path)
            self.assertTrue(result.backup_path.exists())

            loaded = storage.load_current()
            self.assertTrue(loaded.found)
            self.assertEqual(loaded.text, text)
            self.assertEqual(loaded.metadata["char_count"], len(text))
            self.assertIn("摘要", loaded.metadata["section_names"])

            export_txt = root / "export.txt"
            storage.export_copy(export_txt, text, "txt")
            self.assertEqual(export_txt.read_text(encoding="utf-8-sig"), text)

            export_json = root / "export.json"
            storage.export_copy(export_json, text, "json")
            self.assertIn('"text"', export_json.read_text(encoding="utf-8"))

            # 第二次修改应生成增量 diff 记录，而不是重复整篇内容。
            updated = text + "\n新增一句。"
            second = storage.save_document(
                updated,
                source="test",
                previous_text=text,
            )
            self.assertTrue(second.success)
            self.assertIsNotNone(second.increment_path)
            increment_data = second.increment_path.read_text(encoding="utf-8")
            self.assertIn("新增一句", increment_data)
            self.assertIn('"old_sha256"', increment_data)
            self.assertEqual(storage.load_current().text, updated)

    def test_save_document_metadata_document_name(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            _config, _cipher, storage, _versions, _logger = make_env(root)
            result = storage.save_document(
                "来源文档测试",
                source="manual",
                document_name="章节.docx",
            )
            self.assertTrue(result.success)
            loaded = storage.load_current()
            self.assertEqual(loaded.metadata.get("document_name"), "章节.docx")

    def test_import_text_and_json(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            _config, _cipher, storage, _versions, _logger = make_env(root)
            source = root / "paper.txt"
            source.write_text("测试导入", encoding="utf-8")
            self.assertEqual(storage.import_text_file(source), "测试导入")

            gbk_source = root / "paper_gbk.txt"
            gbk_source.write_bytes("国标编码论文".encode("gb18030"))
            self.assertEqual(storage.import_text_file(gbk_source), "国标编码论文")

            json_path = root / "paper.json"
            json_path.write_text('{"text": "JSON 正文"}', encoding="utf-8")
            self.assertEqual(storage.import_text_file(json_path), "JSON 正文")

    def test_encrypted_save_and_wrong_passphrase(self) -> None:
        if importlib.util.find_spec("cryptography") is None:
            self.skipTest("未安装 cryptography")
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            config, cipher, storage, versions, logger = make_env(
                root, encryption=True, passphrase="correct-pass"
            )
            secret = "这是一段需要加密的论文内容。"
            result = storage.save_document(secret, source="test")
            self.assertTrue(result.success)
            raw = storage.current_txt.read_bytes()
            self.assertTrue(raw.startswith(MAGIC))
            self.assertNotIn(secret.encode("utf-8"), raw)

            loaded = storage.load_current()
            self.assertEqual(loaded.text, secret)

            # 错误口令应给出可读错误，而不是显示乱码或崩溃。
            wrong_cipher = LocalCipher(True, "wrong-pass")
            wrong_storage = StorageManager(config, wrong_cipher, logger)
            with self.assertRaises(StorageError):
                wrong_storage.load_current()

            # 加密后的版本索引和快照也不应出现明文。
            record = versions.create_version(
                secret, source="manual", document_name="机密论文.docx"
            )
            self.assertIsNotNone(record)
            self.assertNotIn(secret.encode("utf-8"), versions.index_path.read_bytes())
            self.assertNotIn(
                "机密论文.docx".encode("utf-8"),
                versions.index_path.read_bytes(),
            )
            snapshot = versions.get_version(record.version_id)
            self.assertEqual(snapshot.text, secret)
            self.assertEqual(snapshot.record.document_name, "机密论文.docx")

    def test_word_sync_recovery_roundtrip(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            _config, _cipher, storage, _versions, _logger = make_env(root)
            self.assertIsNone(storage.load_word_sync_recovery())
            path = storage.save_word_sync_recovery(
                "Word 后台实时内容",
                document_key=r"c:\papers\test.docx",
                document_name="test.docx",
                captured_at="2026-11-01T12:00:00+08:00",
            )
            self.assertTrue(path.exists())
            payload = storage.load_word_sync_recovery()
            self.assertIsNotNone(payload)
            self.assertEqual(payload["text"], "Word 后台实时内容")
            self.assertEqual(payload["document_name"], "test.docx")
            self.assertEqual(payload["char_count"], len("Word 后台实时内容"))
            self.assertIn("sha256", payload)

    def test_word_sync_recovery_encrypted(self) -> None:
        if importlib.util.find_spec("cryptography") is None:
            self.skipTest("未安装 cryptography")
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            _config, _cipher, storage, _versions, _logger = make_env(
                root, encryption=True, passphrase="recovery-pass"
            )
            secret = "Word 后台恢复快照机密内容"
            path = storage.save_word_sync_recovery(
                secret,
                document_key=r"c:\papers\test.docx",
                document_name="test.docx",
            )
            raw = path.read_bytes()
            self.assertNotIn(secret.encode("utf-8"), raw)
            self.assertEqual(storage.load_word_sync_recovery()["text"], secret)

    def test_docx_roundtrip_when_dependency_available(self) -> None:
        if importlib.util.find_spec("docx") is None:
            self.skipTest("未安装 python-docx")
        text = "摘要\n这是摘要。\n\n1 研究方法\n这是方法。"
        data = build_docx_bytes(text)
        self.assertTrue(data.startswith(b"PK"))
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "test.docx"
            path.write_bytes(data)
            extracted = read_docx_text(path)
            self.assertIn("这是摘要", extracted)
            self.assertIn("这是方法", extracted)


class VersionTests(unittest.TestCase):
    def test_create_read_dedupe_and_order(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            _config, _cipher, _storage, versions, _logger = make_env(root)
            first = versions.create_version("第一版", source="manual", note="一")
            self.assertIsNotNone(first)
            self.assertIsNone(
                versions.create_version("第一版", source="manual", note="重复")
            )
            second = versions.create_version("第二版", source="autosave", note="二")
            self.assertIsNotNone(second)

            records = versions.list_versions()
            self.assertEqual([item.version_id for item in records][0], second.version_id)
            self.assertEqual(versions.latest().version_id, second.version_id)
            self.assertEqual(versions.get_version(first.version_id).text, "第一版")
            self.assertTrue(versions.index_path.exists())

    def test_prune_and_recover_index(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            config, cipher, _storage, versions, logger = make_env(root)
            for index in range(14):
                versions.create_version(
                    f"版本内容 {index}",
                    source="autosave",
                    document_name=f"文档{index}.docx",
                )
            self.assertEqual(versions.count, config.max_versions)

            # 模拟索引损坏：快照仍存在，新的管理器应自动重建索引。
            versions.index_path.write_bytes(b"this is not json")
            recovered = VersionManager(config, cipher, logger)
            self.assertEqual(recovered.count, config.max_versions)
            self.assertEqual(len(recovered.list_versions()), config.max_versions)
            self.assertTrue(
                all(record.document_name for record in recovered.list_versions())
            )

    def test_document_name_roundtrip(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            config, cipher, _storage, versions, logger = make_env(root)
            record = versions.create_version(
                "来源文档正文",
                source="word_sync",
                document_name="论文终稿.docx",
            )
            self.assertIsNotNone(record)
            self.assertEqual(record.document_name, "论文终稿.docx")
            self.assertEqual(
                versions.get_version(record.version_id).record.document_name,
                "论文终稿.docx",
            )
            reloaded = VersionManager(config, cipher, logger)
            self.assertEqual(
                reloaded.list_versions()[0].document_name, "论文终稿.docx"
            )

    def test_version_record_old_dict_without_document_name(self) -> None:
        record = VersionRecord.from_dict(
            {
                "version_id": "v_old_001",
                "created_at": "2026-01-01T00:00:00+08:00",
                "timestamp": 1.0,
                "source": "manual",
                "note": "",
                "char_count": 1,
                "sha256": "abc",
                "filename": "v_v_old_001.json",
            }
        )
        self.assertEqual(record.document_name, "")

    def test_create_version_defaults_document_name_empty(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            _config, _cipher, _storage, versions, _logger = make_env(
                Path(temp_dir)
            )
            record = versions.create_version("无文档名", source="manual")
            self.assertIsNotNone(record)
            self.assertEqual(record.document_name, "")

    def test_dedupe_ignores_document_name(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            _config, _cipher, _storage, versions, _logger = make_env(
                Path(temp_dir)
            )
            first = versions.create_version("相同正文", document_name="A.docx")
            self.assertIsNotNone(first)
            self.assertIsNone(
                versions.create_version("相同正文", document_name="B.docx")
            )
            self.assertEqual(versions.latest().document_name, "A.docx")

    def test_missing_version_raises(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            _config, _cipher, _storage, versions, _logger = make_env(Path(temp_dir))
            with self.assertRaises(VersionError):
                versions.get_version("not-a-real-version")


class VersionDeletionTests(unittest.TestCase):
    def test_delete_one_and_multiple(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            config, cipher, _storage, versions, logger = make_env(root)
            first = versions.create_version("版本一", source="manual")
            second = versions.create_version("版本二", source="manual")
            third = versions.create_version("版本三", source="manual")
            assert first and second and third

            second_path = versions.versions_dir / second.filename
            result = versions.delete_versions([second.version_id, "not-exist"])
            self.assertEqual(result.deleted_count, 1)
            self.assertEqual(result.failed_ids, [])
            self.assertFalse(second_path.exists())
            self.assertEqual(
                [record.version_id for record in versions.list_versions()],
                [third.version_id, first.version_id],
            )
            with self.assertRaises(VersionError):
                versions.get_version(second.version_id)

            # 索引也持久化了删除结果。
            reloaded = VersionManager(config, cipher, logger)
            self.assertEqual(reloaded.count, 2)
            self.assertEqual(
                [record.version_id for record in reloaded.list_versions()],
                [third.version_id, first.version_id],
            )

    def test_delete_all_reload_and_recreate(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            config, cipher, _storage, versions, logger = make_env(root)
            for index in range(3):
                versions.create_version(f"内容 {index}", source="manual")
            self.assertEqual(versions.count, 3)
            result = versions.delete_all_versions()
            self.assertEqual(result.deleted_count, 3)
            self.assertEqual(versions.count, 0)
            self.assertIsNone(versions.latest())
            self.assertEqual(list(versions.versions_dir.glob("v_*.json")), [])
            self.assertTrue(versions.index_path.exists())

            reloaded = VersionManager(config, cipher, logger)
            self.assertEqual(reloaded.count, 0)
            new_record = reloaded.create_version("清空后的新版本", source="manual")
            self.assertIsNotNone(new_record)
            self.assertEqual(reloaded.count, 1)

    def test_deleted_snapshot_not_recovered_after_index_corruption(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            config, cipher, _storage, versions, logger = make_env(root)
            first = versions.create_version("保留版本", source="manual")
            second = versions.create_version("待删除版本", source="manual")
            assert first and second
            versions.delete_versions([second.version_id])
            versions.index_path.write_bytes(b"corrupted index")

            recovered = VersionManager(config, cipher, logger)
            self.assertEqual(recovered.count, 1)
            self.assertEqual(recovered.latest().version_id, first.version_id)

    def test_unlink_failure_keeps_record(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            _config, _cipher, _storage, versions, _logger = make_env(root)
            record = versions.create_version("无法删除的文件", source="manual")
            assert record is not None
            path = versions.versions_dir / record.filename
            path.unlink()
            path.mkdir()  # 让 unlink 失败（Windows 上为 PermissionError）

            result = versions.delete_versions([record.version_id])
            self.assertEqual(result.deleted_count, 0)
            self.assertEqual(result.failed_ids, [record.version_id])
            self.assertEqual(versions.count, 1)
            self.assertEqual(versions.latest().version_id, record.version_id)

    def test_path_like_id_is_ignored(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            _config, _cipher, _storage, versions, _logger = make_env(root)
            record = versions.create_version("安全测试", source="manual")
            assert record is not None
            sentinel = root / "data" / "current.txt"
            sentinel.write_text("SAFE", encoding="utf-8")

            result = versions.delete_versions(["../../current.txt", "..\\x"])
            self.assertEqual(result.deleted_count, 0)
            self.assertEqual(versions.count, 1)
            self.assertEqual(sentinel.read_text(encoding="utf-8"), "SAFE")
            # 版本保持可读，未受路径式 ID 影响。
            self.assertEqual(
                versions.get_version(record.version_id).text, "安全测试"
            )


if __name__ == "__main__":
    unittest.main()
