"""读取 WPS 本地备份快照（实验性，默认关闭）。

WPS 会在 ``%APPDATA%\\kingsoft\\office6\\backup`` 下按
``<原文件名>.<32位十六进制>.<17位时间戳>.wps`` 的规则生成备份。
这些备份通常是 DOCX zip 包，可以用 :mod:`paper_assistant.docx_text`
直接解析，从而看到“尚未保存到源文件”的草稿内容。

重要限制（因此默认关闭）：
- 这是 WPS 未公开的行为，不同版本可能改变路径/命名/格式；
- 备份间隔由 WPS 决定，可能十几分钟甚至完全不生成；
- 备份文件可能加密、损坏或正在写入，解析失败只记日志并跳过；
- 本模块只读，不删除、不移动、不写入备份目录。

实验功能永远不能替代“文件监视”主路径：只有主监视目标存在时才启用，
并且 GUI 会优先采用磁盘上已保存的 docx。
"""

from __future__ import annotations

import logging
import os
import re
import threading
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from .docx_text import read_text_from_bytes
from .utils import sha256_text

# 文件名示例：示例文档.docx.3FE2706F...C4A.20261202153240231.wps
_BACKUP_NAME_RE = re.compile(
    r"^(?P<name>.+)\.(?P<digest>[0-9A-Fa-f]{32})\.(?P<stamp>\d{17})\.wps$",
    re.IGNORECASE,
)


def default_backup_dir() -> Path:
    """返回 WPS 默认备份目录；不保证存在。"""
    appdata = os.environ.get("APPDATA", "").strip()
    if appdata:
        return Path(appdata) / "kingsoft" / "office6" / "backup"
    return Path.home() / "AppData" / "Roaming" / "kingsoft" / "office6" / "backup"


@dataclass(frozen=True)
class WpsBackupFile:
    """备份目录中一个匹配目标的快照文件（尚未解析内容）。"""

    path: Path
    document_name: str
    digest: str
    stamp: str
    captured_at: str
    mtime: float
    size: int


@dataclass(frozen=True)
class WpsBackupSnapshot:
    """解析成功的 WPS 草稿快照。"""

    path: str
    document_name: str
    text: str
    text_hash: str
    captured_at: str
    stamp: str
    mtime: float
    size: int

    @property
    def captured_timestamp(self) -> float:
        """文件名时间戳对应的 Unix 时间；解析失败时退回文件 mtime。"""
        try:
            return datetime.strptime(self.stamp[:14], "%Y%m%d%H%M%S").timestamp()
        except (TypeError, ValueError):
            return self.mtime


def parse_backup_filename(name: str) -> tuple[str, str, str] | None:
    """解析备份文件名，返回 (原文件名, 32 位摘要, 17 位时间戳)。

    命名不符合规则或时间戳非法时返回 None。
    """
    match = _BACKUP_NAME_RE.match(str(name or ""))
    if match is None:
        return None
    stamp = match.group("stamp")
    try:
        datetime.strptime(stamp[:14], "%Y%m%d%H%M%S")
    except ValueError:
        return None
    return match.group("name"), match.group("digest"), stamp


def _stamp_to_iso(stamp: str) -> str:
    try:
        return datetime.strptime(stamp[:14], "%Y%m%d%H%M%S").isoformat(
            timespec="seconds"
        )
    except ValueError:
        return ""


def find_latest_backup(
    target_path: str | Path,
    *,
    backup_dir: str | Path | None = None,
    logger: logging.Logger | None = None,
) -> WpsBackupFile | None:
    """在备份目录中找目标文件名匹配、时间戳最新的一个快照。

    只按文件名前缀匹配；不读取内容。目录不存在或没有匹配时返回 None。
    文件名时间戳是判断新旧的权威依据，mtime 仅作为同时间戳的兜底。
    """
    target_name = Path(target_path).name
    directory = (
        Path(backup_dir)
        if backup_dir is not None
        else default_backup_dir()
    )
    try:
        if not directory.is_dir():
            return None
        entries = list(os.scandir(directory))
    except OSError as exc:
        if logger is not None:
            logger.debug("无法扫描 WPS 备份目录 %s：%s", directory, exc)
        return None

    latest: WpsBackupFile | None = None
    target_key = target_name.casefold()
    for entry in entries:
        parsed = parse_backup_filename(entry.name)
        if parsed is None:
            continue
        name, digest, stamp = parsed
        if name.casefold() != target_key:
            continue
        try:
            if not entry.is_file():
                continue
            stat = entry.stat()
        except OSError:
            continue
        candidate = WpsBackupFile(
            path=Path(entry.path),
            document_name=name,
            digest=digest,
            stamp=stamp,
            captured_at=_stamp_to_iso(stamp),
            mtime=stat.st_mtime,
            size=stat.st_size,
        )
        if latest is None or (candidate.stamp, candidate.mtime) > (
            latest.stamp,
            latest.mtime,
        ):
            latest = candidate
    return latest


def read_backup_text(
    backup: WpsBackupFile | str | Path,
    *,
    logger: logging.Logger | None = None,
    log_failure: bool = True,
) -> str | None:
    """读取并解析一个 WPS 备份文件；失败返回 None（只记日志）。

    备份可能正在写入、加密或损坏，因此所有异常都在这里吞掉；
    调用方（实验功能）绝不能因为备份失败影响主流程。
    ``log_failure=False`` 供 watcher 使用，由 watcher 按时间戳自行节流。
    """
    path = backup.path if isinstance(backup, WpsBackupFile) else Path(backup)
    try:
        data = path.read_bytes()
        return read_text_from_bytes(data)
    except Exception as exc:  # noqa: BLE001 - 备份格式不可控
        if logger is not None and log_failure:
            logger.info(
                "WPS 备份快照读取失败（已跳过）：%s（%s）", path.name, exc
            )
        return None


class WpsBackupWatcher:
    """后台轮询 WPS 备份目录，把“新草稿”通过回调交给 GUI。

    只在目标文件设置后才启动；测试可直接调用 :meth:`poll_once`。
    """

    def __init__(
        self,
        *,
        poll_interval_ms: int = 5000,
        on_snapshot,
        backup_dir: str | Path | None = None,
        allow_wps: bool = False,
        logger: logging.Logger | None = None,
    ) -> None:
        try:
            seconds = int(poll_interval_ms) / 1000.0
        except (TypeError, ValueError):
            seconds = 5.0
        self._poll_interval_seconds = max(1.0, min(60.0, seconds))
        self.on_snapshot = on_snapshot
        self.backup_dir = backup_dir
        self.allow_wps = bool(allow_wps)
        self.logger = logger or logging.getLogger("paper_assistant")

        self._stop_event = threading.Event()
        self._thread: threading.Thread | None = None
        self._lock = threading.RLock()
        self._target_path = ""
        self._target_name = ""
        self._last_stamp = ""
        self._last_text_hash: str | None = None
        self._failed_stamps: set[str] = set()
        self._missing_dir_logged = False

    @property
    def current_target(self) -> str:
        with self._lock:
            return self._target_path

    @property
    def is_running(self) -> bool:
        thread = self._thread
        return bool(thread and thread.is_alive())

    def set_target(self, target_path: str | Path | None) -> bool:
        """设置主监视目标；只接受 .docx，切换时重置去重状态。"""
        text = str(target_path or "").strip()
        if not text:
            with self._lock:
                self._target_path = ""
                self._target_name = ""
                self._last_stamp = ""
                self._last_text_hash = None
                self._failed_stamps.clear()
            return False
        try:
            resolved = str(Path(text).expanduser().resolve())
        except OSError:
            return False
        allowed = {".docx"}
        if self.allow_wps:
            allowed.add(".wps")
        if Path(resolved).suffix.lower() not in allowed:
            return False
        if Path(resolved).name.startswith("~$"):
            return False
        with self._lock:
            changed = resolved != self._target_path
            self._target_path = resolved
            self._target_name = Path(resolved).name
            if changed:
                self._last_stamp = ""
                self._last_text_hash = None
                self._failed_stamps.clear()
        return True

    def start(self) -> bool:
        with self._lock:
            if not self._target_name:
                return False
        if self.is_running:
            return True
        self._stop_event.clear()
        self._thread = threading.Thread(
            target=self._run, name="wps-backup", daemon=True
        )
        self._thread.start()
        return True

    def stop(self, join_timeout: float = 1.5) -> None:
        self._stop_event.set()
        thread = self._thread
        if thread and thread.is_alive():
            thread.join(timeout=join_timeout)
        self._thread = None

    def poll_once(self) -> WpsBackupSnapshot | None:
        """扫描一次备份目录；有新且内容变化的草稿时回调并返回快照。"""
        with self._lock:
            target_path = self._target_path
            target_name = self._target_name
            last_stamp = self._last_stamp
        if not target_path or not target_name:
            return None

        directory = (
            Path(self.backup_dir)
            if self.backup_dir is not None
            else default_backup_dir()
        )
        if directory.is_dir():
            self._missing_dir_logged = False
        elif not self._missing_dir_logged:
            self.logger.info(
                "WPS 备份目录不存在，实验功能暂时无效：%s", directory
            )
            self._missing_dir_logged = True

        latest = find_latest_backup(
            target_path, backup_dir=self.backup_dir, logger=self.logger
        )
        if latest is None:
            return None
        if last_stamp and latest.stamp <= last_stamp:
            return None

        text = read_backup_text(
            latest, logger=self.logger, log_failure=False
        )
        if text is None:
            with self._lock:
                first_failure = latest.stamp not in self._failed_stamps
                self._failed_stamps.add(latest.stamp)
            if first_failure:
                self.logger.warning(
                    "WPS 草稿快照暂不可读，稍后重试：%s", latest.path.name
                )
            else:
                self.logger.debug(
                    "WPS 草稿快照仍不可读：%s", latest.path.name
                )
            # 不推进 last_stamp，下一次轮询继续尝试；文件写完后即可读到。
            return None

        text_hash = sha256_text(text)
        with self._lock:
            if (
                self._last_text_hash is not None
                and text_hash == self._last_text_hash
            ):
                self._last_stamp = latest.stamp
                return None
            self._last_stamp = latest.stamp
            self._last_text_hash = text_hash

        snapshot = WpsBackupSnapshot(
            path=str(latest.path),
            document_name=latest.document_name,
            text=text,
            text_hash=text_hash,
            captured_at=latest.captured_at,
            stamp=latest.stamp,
            mtime=latest.mtime,
            size=latest.size,
        )
        try:
            self.on_snapshot(snapshot)
        except Exception:
            self.logger.exception("WPS 草稿快照回调失败")
        return snapshot

    def _run(self) -> None:
        while not self._stop_event.is_set():
            try:
                self.poll_once()
            except Exception:
                self.logger.exception("WPS 备份监听循环出现未预期异常")
            self._stop_event.wait(self._poll_interval_seconds)
