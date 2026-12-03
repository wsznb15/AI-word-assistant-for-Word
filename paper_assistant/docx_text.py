"""从 DOCX 字节或文件提取纯文本。

优先使用 python-docx；如果遇到宏文档（docm/macroEnabled）或
python-docx 无法识别的包结构，则直接解压 zip 并解析
``word/document.xml``，保证文件监视不会因为一个格式细节完全失效。

输出口径与 :func:`paper_assistant.storage.read_docx_text` 保持一致：
- 先输出正文段落，再输出顶层表格；
- 表格每行用制表符分隔单元格，单元格内换行折叠为空格；
- 最后去掉首尾空行。

本模块只读，不修改任何文件；不依赖 Office。
"""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

# WordprocessingML 主命名空间。lxml 与标准库 ElementTree 都支持 Clark 写法。
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_W = "{" + W_NS + "}"


class DocxTextError(RuntimeError):
    """DOCX 文本提取失败（文件损坏、不是 docx、缺少正文等）。"""


def _compose_python_docx(document: object) -> str:
    """把 python-docx 的 Document 转成与 storage 一致的纯文本。"""
    parts: list[str] = []
    for paragraph in getattr(document, "paragraphs", []):
        parts.append(getattr(paragraph, "text", ""))

    for table in getattr(document, "tables", []):
        for row in getattr(table, "rows", []):
            cells = [
                getattr(cell, "text", "").replace("\n", " ").strip()
                for cell in getattr(row, "cells", [])
            ]
            if any(cells):
                parts.append("\t".join(cells))
    return "\n".join(parts).strip("\n")


def _read_with_python_docx(data: bytes) -> str:
    """使用 python-docx 读取；导入或解析失败时由调用方回退。"""
    from docx import Document  # 延迟导入，缺少依赖时仍可走 XML 回退

    document = Document(io.BytesIO(data))
    return _compose_python_docx(document)


def _xml_paragraph_text(paragraph: object) -> str:
    """提取一个 w:p 内的文字，保留制表符与手动换行。"""
    parts: list[str] = []
    for node in paragraph.iter():  # type: ignore[attr-defined]
        tag = getattr(node, "tag", "")
        if tag == _W + "t":
            parts.append(getattr(node, "text", "") or "")
        elif tag == _W + "tab":
            parts.append("\t")
        elif tag in {_W + "br", _W + "cr"}:
            parts.append("\n")
    return "".join(parts)


def _read_with_xml(data: bytes) -> str:
    """直接解压 docx 并解析 word/document.xml。"""
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            xml_bytes = archive.read("word/document.xml")
    except (KeyError, OSError, RuntimeError, zipfile.BadZipFile) as exc:
        raise DocxTextError(f"DOCX 压缩包中缺少可读的 word/document.xml：{exc}") from exc

    try:
        from lxml import etree  # python-docx 的依赖，通常一定存在

        root = etree.fromstring(xml_bytes)
    except ImportError:
        import xml.etree.ElementTree as ElementTree

        try:
            root = ElementTree.fromstring(xml_bytes)
        except ElementTree.ParseError as exc:
            raise DocxTextError(f"word/document.xml 解析失败：{exc}") from exc
    except Exception as exc:
        raise DocxTextError(f"word/document.xml 解析失败：{exc}") from exc

    body = root.find(_W + "body")
    if body is None:
        raise DocxTextError("DOCX 缺少 w:body，无法读取正文。")

    parts: list[str] = []

    # 与 python-docx 的 document.paragraphs 一致：只取 body 的直接段落。
    for child in body:
        if getattr(child, "tag", "") == _W + "p":
            parts.append(_xml_paragraph_text(child))

    # 与 python-docx 的 document.tables 一致：只取 body 的顶层表格。
    for child in body:
        if getattr(child, "tag", "") != _W + "tbl":
            continue
        for row in child.findall(_W + "tr"):
            cells: list[str] = []
            for cell in row.findall(_W + "tc"):
                cell_text = "\n".join(
                    _xml_paragraph_text(p) for p in cell.findall(_W + "p")
                )
                cells.append(cell_text.replace("\n", " ").strip())
            if any(cells):
                parts.append("\t".join(cells))

    return "\n".join(parts).strip("\n")


def read_text_from_bytes(data: bytes) -> str:
    """从 DOCX 的字节内容提取纯文本。

    先尝试 python-docx；任何解析失败（宏文档、content-type 异常、
    包结构不标准等）都会回退到 zip + XML。两种方式都失败时抛出
    :class:`DocxTextError`。
    """
    if not isinstance(data, (bytes, bytearray)):
        raise TypeError("data 必须是 bytes 或 bytearray")
    raw = bytes(data)

    python_docx_error: Exception | None = None
    try:
        return _read_with_python_docx(raw)
    except Exception as exc:  # noqa: BLE001 - 需要覆盖 python-docx 的各种解析异常
        python_docx_error = exc

    try:
        return _read_with_xml(raw)
    except Exception as exc:  # noqa: BLE001 - 统一转换成可展示错误
        raise DocxTextError(
            f"无法读取 DOCX 文本（python-docx：{python_docx_error}；XML：{exc}）"
        ) from exc


def read_text_from_path(path: str | Path) -> str:
    """读取本地 DOCX 文件并提取纯文本。

    文件读取错误（PermissionError/OSError）原样抛出，交给文件监视层
    做重试和状态提示；内容解析错误统一为 :class:`DocxTextError`。
    """
    return read_text_from_bytes(Path(path).read_bytes())
