"""通用小工具函数。

这里只放不依赖业务对象的底层工具，例如：
- 原子写入文件（防止写一半断电导致文件损坏）；
- 文本哈希、文本差异摘要与并排差异对比；
- 时间格式化与文件名清理。

所有函数都尽量使用 Python 标准库，方便项目在离线环境下运行。
"""

from __future__ import annotations

import difflib
import hashlib
import os
import re
import tempfile
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Iterable


def now_local() -> datetime:
    """返回带本地时区信息的当前时间。"""
    return datetime.now().astimezone()


def now_iso() -> str:
    """返回适合写入 JSON 的本地时间字符串。"""
    return now_local().isoformat(timespec="seconds")


def now_display() -> str:
    """返回适合显示在界面上的时间字符串。"""
    return now_local().strftime("%Y-%m-%d %H:%M:%S")


def now_for_filename() -> str:
    """返回可安全用于文件名的精确时间戳。"""
    # 加入微秒，避免同一秒内生成多个备份时文件名冲突。
    return now_local().strftime("%Y%m%d_%H%M%S_%f")


def sha256_text(text: str) -> str:
    """计算文本的 SHA-256，用于版本去重和内容校验。"""
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def sha256_bytes(data: bytes) -> str:
    """计算字节内容的 SHA-256。"""
    return hashlib.sha256(data).hexdigest()


def normalize_newlines(text: str) -> str:
    """统一换行符，避免 Windows / Linux 换行差异造成重复导入。"""
    return text.replace("\r\n", "\n").replace("\r", "\n")


def normalize_for_compare(text: str) -> str:
    """生成用于“内容是否相同”的规范化文本。

    只去除首尾空白并统一换行，不压缩正文中的空格。这样不会把
    两个语义不同的段落误判为相同。
    """
    return normalize_newlines(text).strip()


def text_for_compare_hash(text: str) -> str:
    """计算比较用文本的哈希。"""
    return sha256_text(normalize_for_compare(text))


def ensure_dir(path: Path) -> Path:
    """确保目录存在并返回目录对象。"""
    path.mkdir(parents=True, exist_ok=True)
    return path


def atomic_write_bytes(path: Path, data: bytes) -> None:
    """原子写入字节内容。

    写入策略：
    1. 在目标目录创建临时文件；
    2. 刷新并关闭临时文件；
    3. 用 ``os.replace`` 原子替换目标文件。

    这样即使程序在写入过程中崩溃，也不会留下半截的目标文件。
    调用方负责处理权限不足、磁盘已满等异常。
    """
    path = Path(path)
    ensure_dir(path.parent)
    fd, temp_name = tempfile.mkstemp(
        prefix=f".{path.name}.", suffix=".tmp", dir=str(path.parent)
    )
    temp_path = Path(temp_name)
    try:
        with os.fdopen(fd, "wb") as temp_file:
            temp_file.write(data)
            temp_file.flush()
            os.fsync(temp_file.fileno())
        os.replace(temp_path, path)
    except Exception:
        # 清理临时文件，避免留下垃圾文件；清理失败也不掩盖原始异常。
        try:
            temp_path.unlink(missing_ok=True)
        except OSError:
            pass
        raise


def atomic_write_text(path: Path, text: str, encoding: str = "utf-8") -> None:
    """原子写入文本内容。"""
    atomic_write_bytes(path, text.encode(encoding))


def safe_filename(name: str, fallback: str = "untitled") -> str:
    """把用户输入转换为安全的文件名片段。"""
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name).strip(" .")
    return cleaned[:80] or fallback


def format_size(char_count: int) -> str:
    """把字符数格式化为便于阅读的文本。"""
    if char_count >= 10000:
        return f"{char_count / 10000:.1f} 万字"
    return f"{char_count} 字"


def describe_text_change(old: str, new: str, preview_limit: int = 120) -> str:
    """生成简洁的文本变化说明，用于日志与版本说明。

    不做完整的 diff 存储（论文版本本身已经是完整快照），只计算
    新增/删除字符数和变化位置附近的短预览，避免日志无限膨胀。
    """
    old = normalize_newlines(old or "")
    new = normalize_newlines(new or "")
    if old == new:
        return "内容无变化"

    # 计算公共前缀和公共后缀，定位变化区间。
    prefix_len = 0
    max_prefix = min(len(old), len(new))
    while prefix_len < max_prefix and old[prefix_len] == new[prefix_len]:
        prefix_len += 1

    suffix_len = 0
    max_suffix = min(len(old), len(new)) - prefix_len
    while (
        suffix_len < max_suffix
        and old[len(old) - 1 - suffix_len] == new[len(new) - 1 - suffix_len]
    ):
        suffix_len += 1

    old_changed = old[prefix_len : len(old) - suffix_len if suffix_len else len(old)]
    new_changed = new[prefix_len : len(new) - suffix_len if suffix_len else len(new)]
    # 按变化区间计算新增/删除字符数，替换场景下也直观。
    added = len(new_changed)
    removed = len(old_changed)
    preview = new_changed[:preview_limit].replace("\n", " ")
    if len(new_changed) > preview_limit:
        preview += "…"

    if not preview:
        # 变化主要是删除时，展示被删除内容的预览。
        preview = old_changed[:preview_limit].replace("\n", " ")
        if len(old_changed) > preview_limit:
            preview += "…"

    return f"+{added}/-{removed} 字符；变化预览：{preview or '（空）'}"


@dataclass(frozen=True)
class DiffSegment:
    """差异行内的一段文字。kind 为 equal / delete / insert。"""

    kind: str
    text: str


@dataclass
class DiffRow:
    """并排对比中的一行：左侧历史版本、右侧当前内容。"""

    kind: str  # equal / replace / delete / insert
    old_line_no: int | None
    new_line_no: int | None
    old_segments: list[DiffSegment]
    new_segments: list[DiffSegment]


@dataclass
class DiffResult:
    rows: list[DiffRow]
    added_chars: int
    deleted_chars: int
    changed_rows: int
    identical: bool


def _split_compare_lines(text: str) -> list[str]:
    """按行切分，且只移除一个末尾空行，保留正文中的空行。"""
    if not text:
        return []
    lines = text.split("\n")
    if lines and lines[-1] == "":
        lines.pop()
    return lines


def _whole_line_segments(line: str, kind: str) -> list[DiffSegment]:
    return [DiffSegment(kind, line)] if line else []


def _char_segments(
    old_line: str, new_line: str
) -> tuple[list[DiffSegment], list[DiffSegment]]:
    """对一对替换行做字符级差异，返回左右两边的片段。"""
    old_segments: list[DiffSegment] = []
    new_segments: list[DiffSegment] = []
    matcher = difflib.SequenceMatcher(None, old_line, new_line, autojunk=False)
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            old_segments.append(DiffSegment("equal", old_line[i1:i2]))
            new_segments.append(DiffSegment("equal", new_line[j1:j2]))
        elif tag == "delete":
            old_segments.append(DiffSegment("delete", old_line[i1:i2]))
        elif tag == "insert":
            new_segments.append(DiffSegment("insert", new_line[j1:j2]))
        else:  # replace：两边都是修改内容
            if i1 != i2:
                old_segments.append(DiffSegment("delete", old_line[i1:i2]))
            if j1 != j2:
                new_segments.append(DiffSegment("insert", new_line[j1:j2]))
    return old_segments, new_segments


def build_side_by_side_diff(
    old_text: str,
    new_text: str,
    *,
    max_inline_chars: int = 4000,
    max_inline_product: int = 20_000_000,
    line_autojunk_threshold: int = 4000,
) -> DiffResult:
    """生成左右并排对比所需的逐行差异数据。

    左侧为 old_text（历史版本），右侧为 new_text（当前编辑区）。
    - 先按行比较，再对替换行做字符级比较，便于界面高亮到具体文字；
    - 对超长行和大量替换设置上限，超出时退化为整行标红/标绿，避免卡顿。
    """
    old_normalized = normalize_newlines(old_text or "")
    new_normalized = normalize_newlines(new_text or "")
    identical = old_normalized == new_normalized
    old_lines = _split_compare_lines(old_normalized)
    new_lines = _split_compare_lines(new_normalized)

    matcher = difflib.SequenceMatcher(
        None,
        old_lines,
        new_lines,
        autojunk=(len(old_lines) + len(new_lines) > line_autojunk_threshold),
    )

    rows: list[DiffRow] = []
    remaining_budget = max_inline_product

    def add_equal(old_index: int, new_index: int) -> None:
        text = old_lines[old_index]
        rows.append(
            DiffRow(
                "equal",
                old_index + 1,
                new_index + 1,
                [DiffSegment("equal", text)],
                [DiffSegment("equal", new_lines[new_index])],
            )
        )

    def add_delete(old_index: int) -> None:
        rows.append(
            DiffRow(
                "delete",
                old_index + 1,
                None,
                _whole_line_segments(old_lines[old_index], "delete"),
                [],
            )
        )

    def add_insert(new_index: int) -> None:
        rows.append(
            DiffRow(
                "insert",
                None,
                new_index + 1,
                [],
                _whole_line_segments(new_lines[new_index], "insert"),
            )
        )

    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            for offset in range(i2 - i1):
                add_equal(i1 + offset, j1 + offset)
        elif tag == "delete":
            for old_index in range(i1, i2):
                add_delete(old_index)
        elif tag == "insert":
            for new_index in range(j1, j2):
                add_insert(new_index)
        else:  # replace
            pair_count = min(i2 - i1, j2 - j1)
            for offset in range(pair_count):
                old_index = i1 + offset
                new_index = j1 + offset
                old_line = old_lines[old_index]
                new_line = new_lines[new_index]
                product = len(old_line) * len(new_line)
                inline = (
                    len(old_line) + len(new_line) <= max_inline_chars
                    and product <= remaining_budget
                )
                if inline:
                    remaining_budget -= product
                    old_segments, new_segments = _char_segments(
                        old_line, new_line
                    )
                else:
                    old_segments = _whole_line_segments(old_line, "delete")
                    new_segments = _whole_line_segments(new_line, "insert")
                rows.append(
                    DiffRow(
                        "replace",
                        old_index + 1,
                        new_index + 1,
                        old_segments,
                        new_segments,
                    )
                )
            for old_index in range(i1 + pair_count, i2):
                add_delete(old_index)
            for new_index in range(j1 + pair_count, j2):
                add_insert(new_index)

    deleted_chars = sum(
        len(segment.text)
        for row in rows
        for segment in row.old_segments
        if segment.kind == "delete"
    )
    added_chars = sum(
        len(segment.text)
        for row in rows
        for segment in row.new_segments
        if segment.kind == "insert"
    )
    changed_rows = sum(1 for row in rows if row.kind != "equal")
    return DiffResult(
        rows=rows,
        added_chars=added_chars,
        deleted_chars=deleted_chars,
        changed_rows=changed_rows,
        identical=identical,
    )


def join_nonempty(parts: Iterable[str], separator: str = "；") -> str:
    """拼接非空字符串，常用于组合设置页提示。"""
    return separator.join(part for part in parts if part)
