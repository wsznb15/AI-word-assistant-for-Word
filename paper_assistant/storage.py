"""论文文件保存、备份和导入模块。

文件布局（以默认 data 目录为例）：

    data/
    ├─ current.txt        # 当前稿纯文本，方便任何软件打开
    ├─ current.json       # 当前稿 + 时间戳 + 章节 + 版本元数据
    ├─ current.docx       # 由程序生成的 Word 副本
    ├─ versions.json      # 版本索引（由 versions.py 管理）
    ├─ versions/          # 每次变化对应的完整快照
    ├─ backups/           # 按时间戳滚动备份
    └─ logs/              # 运行日志与 AI 调用审计

所有写入都是原子写入。某个格式失败（例如 current.docx 被 Word 占用）
不会阻止其他格式保存，并通过 SaveResult 把具体错误返回给 GUI。
"""

from __future__ import annotations

import difflib
import io
import json
import logging
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from .config import AppConfig
from .crypto import CipherError, LocalCipher
from .sections import detect_sections, section_names
from .utils import (
    atomic_write_bytes,
    describe_text_change,
    ensure_dir,
    now_for_filename,
    now_iso,
    normalize_newlines,
    sha256_text,
    safe_filename,
)


class StorageError(RuntimeError):
    """保存或读取过程中的可展示错误。"""


class DocxDependencyError(StorageError):
    """缺少 python-docx，无法生成或读取 DOCX。"""


@dataclass
class SaveResult:
    """一次保存操作的结果。"""

    saved_files: list[Path] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    backup_path: Path | None = None
    increment_path: Path | None = None

    @property
    def success(self) -> bool:
        """只要至少一种主格式写入成功，就认为核心内容已经落盘。"""
        return bool(self.saved_files)

    @property
    def has_errors(self) -> bool:
        return bool(self.errors)


@dataclass
class LoadedDocument:
    """读取当前稿后的返回数据。"""

    text: str = ""
    metadata: dict[str, Any] = field(default_factory=dict)
    source_path: Path | None = None
    warnings: list[str] = field(default_factory=list)

    @property
    def found(self) -> bool:
        return self.source_path is not None


def decode_plain_text(data: bytes) -> str:
    """解码本地纯文本，优先 UTF-8，兼容 Windows 常见的 GB18030。"""
    try:
        return data.decode("utf-8-sig")
    except UnicodeDecodeError:
        return data.decode("gb18030")


def _import_docx() -> tuple[Any, Any, Any]:
    """延迟导入 python-docx，避免未安装时整个程序无法启动。"""
    try:
        from docx import Document
        from docx.oxml.ns import qn
        from docx.shared import Pt
    except ImportError as exc:
        raise DocxDependencyError(
            "缺少 python-docx 依赖，无法处理 DOCX。请执行："
            "pip install python-docx"
        ) from exc
    return Document, qn, Pt


def _set_style_east_asian_font(style: Any, font_name: str, qn: Any) -> None:
    """设置 Word 样式的中文字体，避免只设置 ascii 字体导致中文回退。"""
    style.font.name = font_name
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = rpr.makeelement(qn("w:rFonts"), {})
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), font_name)


def build_docx_bytes(text: str) -> bytes:
    """根据纯文本生成一个基础 DOCX 文档。

    说明：
    - 自动把识别出的章节标题设为 Word 标题样式；
    - 中文正文使用宋体，标题使用黑体；
    - 不追求与学校模板完全一致，用户可在 Word 中继续排版。

    该函数会抛出 DocxDependencyError 或普通异常，由 StorageManager 捕获。
    """
    Document, qn, Pt = _import_docx()
    document = Document()

    normal_style = document.styles["Normal"]
    _set_style_east_asian_font(normal_style, "宋体", qn)
    normal_style.font.size = Pt(11)

    for level in range(1, 4):
        try:
            heading_style = document.styles[f"Heading {level}"]
        except KeyError:
            continue
        _set_style_east_asian_font(heading_style, "黑体", qn)

    lines = normalize_newlines(text).split("\n")
    sections = detect_sections(text)
    heading_levels = {
        section.start_line: min(max(section.level, 1), 4)
        for section in sections
        if section.is_heading
    }

    first_nonempty = next((line.strip() for line in lines if line.strip()), "")
    if first_nonempty:
        document.core_properties.title = first_nonempty[:100]

    for line_no, line in enumerate(lines, start=1):
        if line_no in heading_levels:
            document.add_heading(line.strip(), level=heading_levels[line_no])
        elif line.strip():
            document.add_paragraph(line)
        else:
            # 保留空行，让导出文本的段落间距与原文接近。
            document.add_paragraph("")

    output = io.BytesIO()
    document.save(output)
    return output.getvalue()


def read_docx_text(path: Path) -> str:
    """读取本地 DOCX 的正文，包括简单表格中的文字。"""
    Document, _qn, _Pt = _import_docx()
    document = Document(str(path))
    parts: list[str] = []
    for paragraph in document.paragraphs:
        parts.append(paragraph.text)
    for table in document.tables:
        for row in table.rows:
            cells = [cell.text.replace("\n", " ").strip() for cell in row.cells]
            if any(cells):
                parts.append("\t".join(cells))
    return "\n".join(parts).strip("\n")


class StorageManager:
    """负责当前稿、备份和导入导出。

    该类不管理历史版本列表（见 versions.py），只保存当前工作文件和备份，
    从而让保存模块与版本模块保持清晰边界。
    """

    def __init__(
        self, config: AppConfig, cipher: LocalCipher, logger: logging.Logger
    ) -> None:
        self.config = config
        self.cipher = cipher
        self.logger = logger
        self.data_dir = config.resolved_data_dir
        self.backup_dir = self.data_dir / "backups"
        self.increment_dir = self.data_dir / "increments"
        self.word_sync_dir = self.data_dir / "word_sync"
        self.word_sync_recovery_path = self.word_sync_dir / "latest.json"
        # 文件监视（WPS/任意 docx）使用独立目录，避免与 Word COM 快照互相覆盖。
        self.file_watch_dir = self.data_dir / "file_watch"
        self.file_watch_recovery_path = self.file_watch_dir / "latest.json"
        self.current_txt = self.data_dir / "current.txt"
        self.current_json = self.data_dir / "current.json"
        self.current_docx = self.data_dir / "current.docx"
        try:
            ensure_dir(self.data_dir)
            ensure_dir(self.backup_dir)
            ensure_dir(self.increment_dir)
            ensure_dir(self.word_sync_dir)
            ensure_dir(self.file_watch_dir)
            ensure_dir(self.data_dir / "logs")
        except OSError as exc:
            raise StorageError(f"无法创建数据目录：{self.data_dir}（{exc}）") from exc

    # ------------------------------------------------------------------
    # 保存
    # ------------------------------------------------------------------
    def save_document(
        self,
        text: str,
        *,
        source: str = "autosave",
        current_version_id: str = "",
        note: str = "",
        previous_text: str = "",
        document_name: str = "",
    ) -> SaveResult:
        """保存当前稿到启用的格式，并可选生成时间戳备份。

        返回的 SaveResult 区分：
        - success=True：至少一个格式成功；
        - errors：具体格式失败原因（如 DOCX 被占用）；
        - warnings：非致命问题（如未安装可选依赖）。
        """
        result = SaveResult()
        text = normalize_newlines(text)
        saved_at = now_iso()
        sections = detect_sections(text)
        metadata = {
            "schema_version": 1,
            "saved_at": saved_at,
            "timestamp": time.time(),
            "source": source,
            "note": note,
            "document_name": (document_name or "").strip()[:200],
            "char_count": len(text),
            "sha256": sha256_text(text),
            "current_version_id": current_version_id,
            "title": (next((line.strip() for line in text.split("\n") if line.strip()), "")
                      or "未命名论文")[:100],
            "section_names": section_names(sections),
            "sections": [
                {
                    "category": section.category,
                    "heading": section.heading,
                    "start_line": section.start_line,
                    "end_line": section.end_line,
                    "level": section.level,
                }
                for section in sections
            ],
            "text": text,
        }

        # 每种格式独立保存，互不阻塞。
        if self.config.save_txt:
            try:
                plain_bytes = text.encode("utf-8-sig")
                data = (
                    self.cipher.encrypt_bytes(plain_bytes)
                    if self.cipher.enabled
                    else plain_bytes
                )
                atomic_write_bytes(self.current_txt, data)
                result.saved_files.append(self.current_txt)
            except Exception as exc:
                message = f"TXT 保存失败：{exc}"
                result.errors.append(message)
                self.logger.exception(message)

        if self.config.save_json:
            try:
                json_text = json.dumps(metadata, ensure_ascii=False, indent=2)
                data = self.cipher.encrypt_bytes(json_text.encode("utf-8"))
                atomic_write_bytes(self.current_json, data)
                result.saved_files.append(self.current_json)
            except (OSError, CipherError, TypeError, ValueError) as exc:
                message = f"JSON 保存失败：{exc}"
                result.errors.append(message)
                self.logger.exception(message)

        if self.config.save_docx:
            try:
                docx_data = build_docx_bytes(text)
                data = self.cipher.encrypt_bytes(docx_data)
                atomic_write_bytes(self.current_docx, data)
                result.saved_files.append(self.current_docx)
            except DocxDependencyError as exc:
                message = f"DOCX 未保存：{exc}"
                result.warnings.append(message)
                self.logger.warning(message)
            except PermissionError as exc:
                message = (
                    "DOCX 保存失败：文件可能正被 Word 打开，请关闭后重试。"
                    f"（{exc}）"
                )
                result.errors.append(message)
                self.logger.warning(message)
            except Exception as exc:
                message = f"DOCX 保存失败：{exc}"
                result.errors.append(message)
                self.logger.exception(message)

        # 增量保存：保存“上一版 -> 当前版”的带上下文差异，便于审计与恢复。
        # 全量 current.* 和版本快照仍然保留，避免只依赖 diff 导致链式恢复困难。
        if result.saved_files and previous_text and previous_text != text:
            try:
                result.increment_path = self._write_increment(
                    previous_text, text, source=source, note=note, saved_at=saved_at
                )
            except Exception as exc:
                message = f"增量记录写入失败：{exc}"
                result.warnings.append(message)
                self.logger.exception(message)

        # 只有确实写入且内容有变化，才生成备份，避免强制保存时制造重复备份。
        content_changed = (not previous_text) or (previous_text != text)
        if (
            result.saved_files
            and self.config.backup_every_save
            and content_changed
        ):
            try:
                result.backup_path = self._create_backup(text)
            except Exception as exc:
                message = f"自动备份失败：{exc}"
                result.warnings.append(message)
                self.logger.exception(message)

        # 清理过旧备份，避免长期占满磁盘；清理失败只记录告警。
        try:
            self._cleanup_backups()
        except OSError as exc:
            self.logger.warning("清理旧备份失败：%s", exc)

        if previous_text:
            # 开启加密时，日志不写入正文预览；具体内容已保存在加密增量记录中。
            change_for_log = (
                "内容变化已写入加密增量记录"
                if self.cipher.enabled
                else describe_text_change(previous_text, text)
            )
        else:
            change_for_log = note or "首次保存"
        self.logger.info(
            "保存完成 | source=%s | chars=%d | files=%s | errors=%d | warnings=%d | %s",
            source,
            len(text),
            ", ".join(path.name for path in result.saved_files) or "无",
            len(result.errors),
            len(result.warnings),
            change_for_log,
        )
        return result

    def _write_increment(
        self,
        previous_text: str,
        current_text: str,
        *,
        source: str,
        note: str,
        saved_at: str,
    ) -> Path:
        """写入一次增量修改记录。

        记录的是带 2 行上下文的 unified diff，而不是整篇论文。它与全量版本
        快照配合使用：
        - 快速查看“这次改了什么”；
        - 在版本索引损坏时仍能追溯修改；
        - 当前稿完整保存，不依赖增量链才能恢复。
        """
        old = normalize_newlines(previous_text)
        new = normalize_newlines(current_text)
        diff = "".join(
            difflib.unified_diff(
                old.splitlines(keepends=True),
                new.splitlines(keepends=True),
                fromfile="previous",
                tofile="current",
                n=2,
            )
        )
        payload = {
            "schema_version": 1,
            "created_at": saved_at,
            "timestamp": time.time(),
            "source": source,
            "note": note,
            "old_chars": len(old),
            "new_chars": len(new),
            "old_sha256": sha256_text(old),
            "new_sha256": sha256_text(new),
            "diff": diff,
        }
        base = f"increment_{now_for_filename()}"
        path = self.increment_dir / f"{base}.json"
        suffix = 1
        while path.exists():
            path = self.increment_dir / f"{base}_{suffix}.json"
            suffix += 1
        data = json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8")
        if self.cipher.enabled:
            data = self.cipher.encrypt_bytes(data)
        atomic_write_bytes(path, data)
        self._cleanup_increments()
        self.logger.info("写入增量记录：%s（diff 长度 %d）", path.name, len(diff))
        return path

    def _cleanup_increments(self) -> None:
        """按 max_increments 清理最旧的增量记录。"""
        files = sorted(self.increment_dir.glob("increment_*.json"), key=lambda p: p.name)
        overflow = len(files) - self.config.max_increments
        if overflow <= 0:
            return
        for path in files[:overflow]:
            try:
                path.unlink()
            except OSError as exc:
                self.logger.warning("删除旧增量记录失败 %s：%s", path.name, exc)

    def _create_backup(self, text: str) -> Path:
        """生成一份带时间戳的 TXT 备份。"""
        backup_path = self.backup_dir / f"backup_{now_for_filename()}.txt"
        plain = text.encode("utf-8-sig")
        data = self.cipher.encrypt_bytes(plain) if self.cipher.enabled else plain
        atomic_write_bytes(backup_path, data)
        self.logger.info("已生成备份：%s", backup_path.name)
        return backup_path

    def _cleanup_backups(self) -> None:
        """按文件名时间戳保留最新的 max_backups 个备份。"""
        backups = sorted(
            self.backup_dir.glob("backup_*.txt"),
            key=lambda path: path.name,
        )
        overflow = len(backups) - self.config.max_backups
        if overflow <= 0:
            return
        for path in backups[:overflow]:
            try:
                path.unlink()
                self.logger.info("清理旧备份：%s", path.name)
            except OSError as exc:
                self.logger.warning("无法删除旧备份 %s：%s", path.name, exc)

    # ------------------------------------------------------------------
    # Word 后台同步的快速恢复快照
    # ------------------------------------------------------------------
    def save_word_sync_recovery(
        self,
        text: str,
        *,
        document_key: str,
        document_name: str,
        captured_at: str = "",
        source: str = "word_sync",
    ) -> Path:
        """保存最近一次 Word 后台同步的完整快照。

        这是实时恢复层：Word 每次变化都会覆盖 latest.json，但不触发
        版本、备份和 DOCX 生成，避免后台每 2 秒产生一堆历史文件。
        正式 current/版本仍走 save_document() 与自动保存流程。
        """
        text = normalize_newlines(text or "")
        payload = {
            "schema_version": 1,
            "source": source,
            "document_key": document_key,
            "document_name": document_name,
            "captured_at": captured_at or now_iso(),
            "saved_at": now_iso(),
            "timestamp": time.time(),
            "char_count": len(text),
            "sha256": sha256_text(text),
            "text": text,
        }
        raw = json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8")
        data = self.cipher.encrypt_bytes(raw) if self.cipher.enabled else raw
        atomic_write_bytes(self.word_sync_recovery_path, data)
        return self.word_sync_recovery_path

    def load_word_sync_recovery(self) -> dict[str, Any] | None:
        """读取最近一次 Word 后台恢复快照；文件不存在返回 None。"""
        if not self.word_sync_recovery_path.exists():
            return None
        try:
            raw = self.word_sync_recovery_path.read_bytes()
            decoded = self.cipher.decrypt_bytes(raw).decode("utf-8")
            payload = json.loads(decoded)
            if not isinstance(payload, dict) or not isinstance(
                payload.get("text"), str
            ):
                raise ValueError("恢复快照缺少 text 字段")
            return payload
        except CipherError:
            raise
        except (OSError, UnicodeDecodeError, json.JSONDecodeError, ValueError) as exc:
            raise StorageError(f"Word 恢复快照读取失败：{exc}") from exc

    # ------------------------------------------------------------------
    # 文件监视的快速恢复快照
    # ------------------------------------------------------------------
    def save_file_watch_recovery(
        self,
        text: str,
        *,
        document_key: str,
        document_name: str,
        captured_at: str = "",
        source: str = "doc_watch",
        path: str = "",
    ) -> Path:
        """保存最近一次文件监视的完整快照。

        与 Word 同步快照分开存放：``data/file_watch/latest.json``。
        文件监视每次检测到保存都会更新它，但不直接触发版本或备份；
        正式 current/版本由 GUI 的 save_document() 流程负责。
        """
        text = normalize_newlines(text or "")
        payload = {
            "schema_version": 1,
            "source": source,
            "document_key": document_key,
            "document_name": document_name,
            "path": path,
            "captured_at": captured_at or now_iso(),
            "saved_at": now_iso(),
            "timestamp": time.time(),
            "char_count": len(text),
            "sha256": sha256_text(text),
            "text": text,
        }
        raw = json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8")
        data = self.cipher.encrypt_bytes(raw) if self.cipher.enabled else raw
        atomic_write_bytes(self.file_watch_recovery_path, data)
        return self.file_watch_recovery_path

    def load_file_watch_recovery(self) -> dict[str, Any] | None:
        """读取最近一次文件监视恢复快照；文件不存在返回 None。"""
        if not self.file_watch_recovery_path.exists():
            return None
        try:
            raw = self.file_watch_recovery_path.read_bytes()
            decoded = self.cipher.decrypt_bytes(raw).decode("utf-8")
            payload = json.loads(decoded)
            if not isinstance(payload, dict) or not isinstance(
                payload.get("text"), str
            ):
                raise ValueError("恢复快照缺少 text 字段")
            return payload
        except CipherError:
            raise
        except (OSError, UnicodeDecodeError, json.JSONDecodeError, ValueError) as exc:
            raise StorageError(f"文件监视恢复快照读取失败：{exc}") from exc

    # ------------------------------------------------------------------
    # 读取
    # ------------------------------------------------------------------
    def load_current(self) -> LoadedDocument:
        """恢复上次的当前稿。

        优先读取 JSON（含元数据），失败后回退到 TXT，再回退到 DOCX。
        遇到加密文件但配置不匹配时不会强行显示乱码，而是返回警告；如果
        所有候选都不可读，则抛出 StorageError。
        """
        warnings: list[str] = []
        errors: list[str] = []

        if self.current_json.exists():
            try:
                raw = self.current_json.read_bytes()
                decoded = self.cipher.decrypt_bytes(raw).decode("utf-8")
                payload = json.loads(decoded)
                text = payload.get("text")
                if not isinstance(text, str):
                    raise ValueError("JSON 中缺少 text 字段")
                return LoadedDocument(
                    text=normalize_newlines(text),
                    metadata=payload,
                    source_path=self.current_json,
                    warnings=warnings,
                )
            except Exception as exc:
                message = f"current.json 读取失败，尝试 TXT：{exc}"
                warnings.append(message)
                errors.append(message)
                self.logger.warning(message)

        if self.current_txt.exists():
            try:
                raw = self.current_txt.read_bytes()
                decoded = self.cipher.decrypt_bytes(raw)
                text = decode_plain_text(decoded)
                return LoadedDocument(
                    text=normalize_newlines(text),
                    metadata={},
                    source_path=self.current_txt,
                    warnings=warnings,
                )
            except Exception as exc:
                message = f"current.txt 读取失败：{exc}"
                warnings.append(message)
                errors.append(message)
                self.logger.warning(message)

        if self.current_docx.exists() and not self.cipher.enabled:
            try:
                text = read_docx_text(self.current_docx)
                return LoadedDocument(
                    text=normalize_newlines(text),
                    metadata={},
                    source_path=self.current_docx,
                    warnings=warnings,
                )
            except Exception as exc:
                message = f"current.docx 读取失败：{exc}"
                warnings.append(message)
                errors.append(message)
                self.logger.warning(message)

        if errors:
            # 文件存在但全部读取失败，说明大概率是加密配置不一致或文件损坏。
            raise StorageError("；".join(errors))
        return LoadedDocument(warnings=warnings)

    def import_text_file(self, path: str | Path) -> str:
        """从 TXT / Markdown / DOCX / 应用 JSON 导入正文。"""
        source = Path(path)
        suffix = source.suffix.lower()
        try:
            if suffix == ".docx":
                return read_docx_text(source)
            if suffix == ".json":
                raw = self.cipher.decrypt_bytes(source.read_bytes()).decode(
                    "utf-8-sig"
                )
                payload = json.loads(raw)
                if isinstance(payload, dict) and isinstance(payload.get("text"), str):
                    return normalize_newlines(payload["text"])
                raise StorageError("JSON 文件中没有可识别的 text 字段。")
            if suffix in {".txt", ".md", ".markdown", ".text"}:
                raw = source.read_bytes()
                decoded = self.cipher.decrypt_bytes(raw)
                return normalize_newlines(decode_plain_text(decoded))
            # 未知扩展名按纯文本尝试，避免用户因文件名后缀无法导入。
            raw = source.read_bytes()
            decoded = self.cipher.decrypt_bytes(raw)
            return normalize_newlines(decode_plain_text(decoded))
        except CipherError as exc:
            raise StorageError(f"导入文件解密失败：{exc}") from exc
        except (OSError, UnicodeDecodeError, json.JSONDecodeError) as exc:
            raise StorageError(f"导入文件失败：{exc}") from exc

    # ------------------------------------------------------------------
    # 导出
    # ------------------------------------------------------------------
    def export_copy(
        self, destination: str | Path, text: str, export_format: str
    ) -> Path:
        """导出一份**明文**副本，便于交付或继续在 Word 中排版。

        加密模式下自动保存的文件不可直接打开，因此提供此功能。目标路径
        必须由用户明确选择，程序不会把它当作当前工作文件。
        """
        target = Path(destination)
        ensure_dir(target.parent)
        text = normalize_newlines(text)
        fmt = export_format.lower().lstrip(".")

        try:
            if fmt == "txt":
                atomic_write_bytes(target, text.encode("utf-8-sig"))
            elif fmt == "docx":
                atomic_write_bytes(target, build_docx_bytes(text))
            elif fmt == "json":
                payload = {
                    "schema_version": 1,
                    "exported_at": now_iso(),
                    "title": (next((line.strip() for line in text.split("\n") if line.strip()), "")
                              or "未命名论文")[:100],
                    "char_count": len(text),
                    "sha256": sha256_text(text),
                    "sections": [
                        {
                            "category": section.category,
                            "heading": section.heading,
                            "start_line": section.start_line,
                            "end_line": section.end_line,
                            "level": section.level,
                        }
                        for section in detect_sections(text)
                    ],
                    "text": text,
                }
                atomic_write_bytes(
                    target,
                    json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8"),
                )
            else:
                raise StorageError(f"不支持的导出格式：{export_format}")
        except DocxDependencyError:
            raise
        except Exception as exc:
            raise StorageError(f"导出失败：{exc}") from exc

        self.logger.info("已导出明文副本：%s", target)
        return target

    def suggested_export_name(self, suffix: str) -> str:
        """生成默认导出文件名。"""
        timestamp = now_for_filename()
        return safe_filename(f"论文导出_{timestamp}") + f".{suffix.lstrip('.')}"
