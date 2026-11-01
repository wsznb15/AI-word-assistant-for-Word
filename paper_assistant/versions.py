"""历史版本管理模块。

版本设计：
- 每次内容变化创建一个完整快照（而不是保存 diff），换取实现简单、
  回退可靠；文本文件体积通常远小于图片，几百个版本完全可以接受；
- ``versions.json`` 只保存索引（时间、来源、说明、字符数、哈希等）；
- 每个版本的正文存放在 ``versions/v_<版本号>.json``；
- 索引或快照损坏时，会尽量从快照目录重建索引；
- 加密开启时，索引和快照都会用同一口令加密。

版本号使用“本地时间 + 随机短串”，既可读又能在同一秒并发时保持唯一。
"""

from __future__ import annotations

import json
import logging
import re
import threading
import time
import uuid
from collections.abc import Iterable
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from .config import AppConfig
from .crypto import CipherError, LocalCipher
from .sections import detect_sections, section_names
from .utils import atomic_write_bytes, ensure_dir, now_iso, sha256_text


class VersionError(RuntimeError):
    """版本创建、读取或索引恢复失败。"""


_VERSION_ID_RE = re.compile(r"^[0-9A-Za-z_-]{6,80}$")


@dataclass(frozen=True)
class VersionRecord:
    """版本索引中的一条元数据，不包含正文。"""

    version_id: str
    created_at: str
    timestamp: float
    source: str
    note: str
    char_count: int
    sha256: str
    section_names: list[str] = field(default_factory=list)
    filename: str = ""
    document_name: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "version_id": self.version_id,
            "created_at": self.created_at,
            "timestamp": self.timestamp,
            "source": self.source,
            "note": self.note,
            "char_count": self.char_count,
            "sha256": self.sha256,
            "section_names": list(self.section_names),
            "filename": self.filename,
            "document_name": self.document_name,
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "VersionRecord":
        """从 JSON 数据恢复记录，缺少字段时给出可用默认值。"""
        version_id = str(data.get("version_id") or "")
        filename = str(data.get("filename") or f"v_{version_id}.json")
        return cls(
            version_id=version_id,
            created_at=str(data.get("created_at") or ""),
            timestamp=float(data.get("timestamp") or 0.0),
            source=str(data.get("source") or "unknown"),
            note=str(data.get("note") or ""),
            char_count=int(data.get("char_count") or 0),
            sha256=str(data.get("sha256") or ""),
            section_names=[
                str(item) for item in (data.get("section_names") or []) if item
            ],
            filename=filename,
            document_name=str(data.get("document_name") or "").strip()[:200],
        )


@dataclass
class VersionSnapshot:
    """读取某个版本后得到的元数据 + 正文。"""

    record: VersionRecord
    text: str


@dataclass
class VersionDeleteResult:
    """批量删除版本后的结果。

    ``failed_ids`` 中的版本文件无法删除，因此仍保留在索引和列表中，
    方便用户重试；这比“界面显示已删除但磁盘上仍有文件”更安全。
    """

    deleted_ids: list[str] = field(default_factory=list)
    failed_ids: list[str] = field(default_factory=list)

    @property
    def deleted_count(self) -> int:
        return len(self.deleted_ids)


class VersionManager:
    """管理版本索引与快照文件。"""

    def __init__(
        self, config: AppConfig, cipher: LocalCipher, logger: logging.Logger
    ) -> None:
        self.config = config
        self.cipher = cipher
        self.logger = logger
        self.data_dir = config.resolved_data_dir
        self.versions_dir = ensure_dir(self.data_dir / "versions")
        self.index_path = self.data_dir / "versions.json"
        self._lock = threading.RLock()
        self._versions: list[VersionRecord] = self._load_index_safely()

    # ------------------------------------------------------------------
    # 索引读写
    # ------------------------------------------------------------------
    def _read_encrypted_json(self, path: Path) -> Any:
        raw = path.read_bytes()
        decoded = self.cipher.decrypt_bytes(raw).decode("utf-8")
        return json.loads(decoded)

    def _write_encrypted_json(self, path: Path, payload: Any) -> None:
        text = json.dumps(payload, ensure_ascii=False, indent=2)
        data = self.cipher.encrypt_bytes(text.encode("utf-8"))
        atomic_write_bytes(path, data)

    def _load_index_safely(self) -> list[VersionRecord]:
        """读取索引；损坏时尝试从版本快照目录重建。"""
        index_error: Exception | None = None

        if self.index_path.exists():
            try:
                payload = self._read_encrypted_json(self.index_path)
                raw_versions = payload.get("versions", [])
                if not isinstance(raw_versions, list):
                    raise ValueError("versions 字段不是数组")
                records: list[VersionRecord] = []
                for item in raw_versions:
                    if not isinstance(item, dict):
                        continue
                    record = VersionRecord.from_dict(item)
                    if record.version_id and self._snapshot_path(record).exists():
                        records.append(record)
                    elif record.version_id:
                        self.logger.warning(
                            "版本索引引用了不存在的快照，已跳过：%s",
                            record.version_id,
                        )
                records.sort(key=lambda item: item.timestamp)
                return records
            except Exception as exc:
                index_error = exc
                self.logger.exception("版本索引读取失败，将尝试重建：%s", exc)

        recovered = self._recover_from_snapshots()
        if recovered:
            # 索引已经损坏/缺失。保留一份原文件副本，避免误覆盖后无法排查。
            if self.index_path.exists() and index_error is not None:
                try:
                    backup = self.index_path.with_name(
                        f"versions.json.corrupt_{int(time.time())}"
                    )
                    self.index_path.replace(backup)
                    self.logger.warning("已保留损坏索引副本：%s", backup.name)
                except OSError as exc:
                    self.logger.warning("无法保留损坏索引副本：%s", exc)
            try:
                self._save_index_locked(recovered)
                self.logger.warning("已从 %d 个快照重建版本索引。", len(recovered))
            except Exception as exc:
                self.logger.exception("重建索引写回失败：%s", exc)
            return recovered

        # 没有索引，也没有快照，说明是首次使用。
        snapshot_files = list(self.versions_dir.glob("v_*.json"))
        if snapshot_files:
            raise VersionError(
                "检测到版本快照，但索引和快照都无法读取。请检查加密口令是否与"
                "原有配置一致，或从 backups/ 手动恢复。"
            )
        if self.index_path.exists() and index_error is not None:
            raise VersionError(
                f"版本索引损坏且没有可恢复的快照：{index_error}"
            )
        return []

    def _recover_from_snapshots(self) -> list[VersionRecord]:
        """扫描 versions/ 目录，从每个快照的 record 字段重建索引。"""
        records: list[VersionRecord] = []
        unreadable = 0
        for path in sorted(self.versions_dir.glob("v_*.json")):
            try:
                payload = self._read_encrypted_json(path)
                record_data = payload.get("record", {})
                if not isinstance(record_data, dict):
                    raise ValueError("缺少 record")
                record = VersionRecord.from_dict(record_data)
                if not record.version_id:
                    record = VersionRecord(
                        version_id=path.stem.removeprefix("v_"),
                        created_at=str(payload.get("created_at") or ""),
                        timestamp=0.0,
                        source=str(payload.get("source") or "recovered"),
                        note=str(payload.get("note") or ""),
                        char_count=len(str(payload.get("text") or "")),
                        sha256=sha256_text(str(payload.get("text") or "")),
                        section_names=[],
                        filename=path.name,
                    )
                if not record.filename:
                    record = VersionRecord(**{**record.to_dict(), "filename": path.name})
                records.append(record)
            except Exception as exc:
                unreadable += 1
                self.logger.warning("无法读取版本快照 %s：%s", path.name, exc)

        if unreadable:
            self.logger.warning("有 %d 个版本快照无法读取。", unreadable)
        records.sort(key=lambda item: item.timestamp)
        return records

    def _save_index_locked(self, versions: list[VersionRecord] | None = None) -> None:
        """保存索引。调用方需要持有锁。"""
        records = self._versions if versions is None else versions
        payload = {
            "schema_version": 1,
            "updated_at": now_iso(),
            "versions": [record.to_dict() for record in records],
        }
        self._write_encrypted_json(self.index_path, payload)

    def _snapshot_path(self, record: VersionRecord) -> Path:
        """获得快照路径，并阻止文件名穿越目录。"""
        filename = Path(record.filename or f"v_{record.version_id}.json").name
        return self.versions_dir / filename

    # ------------------------------------------------------------------
    # 创建与读取
    # ------------------------------------------------------------------
    def create_version(
        self,
        text: str,
        *,
        source: str = "autosave",
        note: str = "",
        sections: list[str] | None = None,
        document_name: str = "",
    ) -> VersionRecord | None:
        """创建版本快照。

        - 如果正文与最新版本完全一致，则不重复创建，返回 None；
        - 先写快照，再写索引；快照写入失败会抛出 VersionError；
        - 超过 max_versions 时删除最旧的快照和索引项。
        """
        normalized = (text or "").replace("\r\n", "\n").replace("\r", "\n")
        content_hash = sha256_text(normalized)
        with self._lock:
            latest = self._versions[-1] if self._versions else None
            if latest is not None and latest.sha256 == content_hash:
                return None

            version_id = self._new_version_id()
            filename = f"v_{version_id}.json"
            created_at = now_iso()
            section_list = (
                list(sections)
                if sections is not None
                else section_names(detect_sections(normalized))
            )
            record = VersionRecord(
                version_id=version_id,
                created_at=created_at,
                timestamp=time.time(),
                source=source,
                note=note[:200],
                char_count=len(normalized),
                sha256=content_hash,
                section_names=section_list,
                filename=filename,
                document_name=(document_name or "").strip()[:200],
            )
            payload = {
                "schema_version": 1,
                "record": record.to_dict(),
                "text": normalized,
            }
            snapshot_path = self.versions_dir / filename
            try:
                self._write_encrypted_json(snapshot_path, payload)
            except Exception as exc:
                raise VersionError(f"版本快照写入失败：{exc}") from exc

            self._versions.append(record)
            pruned = self._prune_locked()
            try:
                self._save_index_locked()
            except Exception as exc:
                # 索引写失败时保留内存记录，GUI 仍可显示；下次启动可扫描快照重建。
                raise VersionError(f"版本索引写入失败：{exc}") from exc

            # 加密开启时，说明中可能含修改预览，因此日志只记录存在说明，
            # 不把说明正文写进未加密的 app.log。
            note_for_log = (
                "有说明（内容加密）"
                if self.cipher.enabled and note
                else (note or "无说明")
            )
            self.logger.info(
                "创建版本 %s | source=%s | chars=%d | 清理旧版本=%d | %s",
                version_id,
                source,
                len(normalized),
                pruned,
                note_for_log,
            )
            return record

    def _prune_locked(self) -> int:
        """按 max_versions 清理最旧版本，返回删除数量。"""
        overflow = len(self._versions) - self.config.max_versions
        if overflow <= 0:
            return 0
        removed = self._versions[:overflow]
        for record in removed:
            path = self._snapshot_path(record)
            try:
                path.unlink(missing_ok=True)
            except OSError as exc:
                self.logger.warning("删除旧版本快照失败 %s：%s", path.name, exc)
        del self._versions[:overflow]
        return len(removed)

    def _new_version_id(self) -> str:
        """生成可读且唯一的版本号。"""
        timestamp = time.strftime("%Y%m%d_%H%M%S")
        while True:
            candidate = f"{timestamp}_{uuid.uuid4().hex[:6]}"
            if not any(item.version_id == candidate for item in self._versions):
                return candidate

    def list_versions(self) -> list[VersionRecord]:
        """返回按时间倒序排列的版本元数据。"""
        with self._lock:
            return list(reversed(self._versions))

    def latest(self) -> VersionRecord | None:
        """返回最新版本；没有任何版本时返回 None。"""
        with self._lock:
            return self._versions[-1] if self._versions else None

    def delete_versions(self, version_ids: Iterable[str]) -> VersionDeleteResult:
        """删除指定版本快照和索引记录。

        安全策略：
        - 只根据内存中的 VersionRecord 定位文件，绝不直接使用外部传入 ID 拼路径；
        - 先删除快照文件，再写索引。这样即使索引写入失败，已删除快照也不会
          被之后的“索引损坏重建”重新扫描回来；
        - 某个文件删除失败时保留该版本记录并返回 failed_ids，界面不会误报成功；
        - 当前稿、current.*、backups 都不在这里处理。

        索引写入失败会抛出 VersionError。此时内存版本列表已更新（文件也已
        删除），GUI 应刷新版本树，避免显示已不存在的条目。
        """
        requested = {str(item) for item in version_ids if item}
        if not requested:
            return VersionDeleteResult()

        with self._lock:
            targets = [
                record
                for record in self._versions
                if record.version_id in requested
            ]
            if not targets:
                return VersionDeleteResult()

            deleted_ids: list[str] = []
            failed_ids: list[str] = []
            for record in targets:
                path = self._snapshot_path(record)
                try:
                    # missing_ok=True：文件已经不在了也视为删除成功。
                    path.unlink(missing_ok=True)
                    deleted_ids.append(record.version_id)
                except OSError as exc:
                    failed_ids.append(record.version_id)
                    self.logger.warning(
                        "删除版本快照失败 %s：%s", path.name, exc
                    )

            result = VersionDeleteResult(
                deleted_ids=deleted_ids,
                failed_ids=failed_ids,
            )
            if not deleted_ids:
                return result

            deleted_set = set(deleted_ids)
            self._versions = [
                record
                for record in self._versions
                if record.version_id not in deleted_set
            ]
            try:
                self._save_index_locked()
            except Exception as exc:
                # 快照已经删除，索引暂时保留旧内容；下次启动会跳过缺失快照。
                # 内存列表已经反映删除结果，GUI 在错误路径刷新即可。
                raise VersionError(
                    f"版本快照已删除，但版本索引保存失败：{exc}"
                ) from exc

            self.logger.info(
                "删除历史版本 | 成功=%d | 失败=%d | remaining=%d",
                len(deleted_ids),
                len(failed_ids),
                len(self._versions),
            )
            return result

    def delete_all_versions(self) -> VersionDeleteResult:
        """删除当前索引中的全部历史版本。"""
        with self._lock:
            version_ids = [record.version_id for record in self._versions]
        return self.delete_versions(version_ids)

    def get_version(self, version_id: str) -> VersionSnapshot:
        """读取指定版本的完整正文。"""
        if not _VERSION_ID_RE.fullmatch(version_id):
            raise VersionError("版本号格式不合法。")
        with self._lock:
            record = next(
                (item for item in self._versions if item.version_id == version_id),
                None,
            )
        if record is None:
            raise VersionError(f"未找到版本：{version_id}")

        path = self._snapshot_path(record)
        try:
            payload = self._read_encrypted_json(path)
            text = payload.get("text")
            if not isinstance(text, str):
                raise ValueError("快照缺少 text 字段")
            return VersionSnapshot(record=record, text=text)
        except FileNotFoundError as exc:
            raise VersionError(f"版本快照不存在：{path.name}") from exc
        except CipherError as exc:
            raise VersionError(f"版本解密失败：{exc}") from exc
        except Exception as exc:
            raise VersionError(f"版本读取失败：{exc}") from exc

    @property
    def count(self) -> int:
        """当前版本数量。"""
        with self._lock:
            return len(self._versions)
