"""Word 协同的备选方案：通过 COM 读取已打开的文档。

首选方案是剪贴板监听，因为它不依赖 Word 的 COM 接口，也不需要安装
pywin32。当用户希望直接抓取当前 Word 文档全文时，可以使用本模块。

安全说明：
- 只读取 ``ActiveDocument.Content.Text``，不会修改、保存或关闭文档；
- 不会启动一个新的 Word 进程；找不到正在运行的 Word 时直接给出提示；
- 所有 COM 异常都会转换为 WordReaderError，供 GUI 友好展示。

pywin32 仅 Windows 可用；非 Windows 环境调用会得到明确提示。
"""

from __future__ import annotations

import re
import sys
from dataclasses import dataclass


class WordReaderError(RuntimeError):
    """Word COM 读取失败。"""


@dataclass(frozen=True)
class ActiveWordDocument:
    """COM 读取到的 Word 正文与文档名（不包含文件路径）。"""

    text: str
    name: str = ""
    full_name: str = ""


# Word 控制字符说明：
# \r = 段落标记；\x07 = 单元格/行结束；\x0b = 手动换行；
# \x0c = 分页符；\x01/\x02 等是嵌入对象标记。
_CONTROL_CHARS_RE = re.compile(r"[\x00-\x08\x0e-\x1f]")


def clean_word_text(raw: str) -> str:
    """把 Word 返回的控制字符转换为适合纯文本编辑的形式。"""
    text = raw.replace("\r\n", "\n").replace("\r", "\n")
    text = text.replace("\x0b", "\n")
    text = text.replace("\x0c", "\n")
    text = text.replace("\x07", "\t")
    text = _CONTROL_CHARS_RE.sub("", text)
    return text.strip("\n")


def is_com_supported() -> bool:
    """当前平台是否支持 Word COM。"""
    return sys.platform.startswith("win")


def read_active_word_document_info() -> ActiveWordDocument:
    """读取当前正在编辑的 Word 文档正文和文档名。

    必须在工作线程中调用时，本函数会自行执行 CoInitialize/CoUninitialize，
    因此不会把 COM 线程模型问题抛给调用方。
    """
    if not is_com_supported():
        raise WordReaderError("Word COM 读取仅支持 Windows。")

    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except ImportError as exc:
        raise WordReaderError(
            "缺少 pywin32 依赖，无法使用 COM 读取 Word。请执行："
            "pip install pywin32；或改用剪贴板协同方式。"
        ) from exc

    initialized = False
    try:
        pythoncom.CoInitialize()
        initialized = True
        try:
            # GetActiveObject 只连接已经运行的 Word，不会额外启动一个进程。
            word = win32com.client.GetActiveObject("Word.Application")
        except Exception as exc:
            raise WordReaderError(
                "未检测到正在运行的 Word，或 Word 尚未完成启动。"
                "请先打开论文文档，再点击“读取 Word”。"
            ) from exc

        try:
            document = word.ActiveDocument
        except Exception as exc:
            raise WordReaderError(
                "Word 当前没有活动文档，请先在 Word 中打开并切换到论文文档。"
            ) from exc

        document_name = ""
        full_name = ""
        try:
            document_name = str(document.Name or "").strip()
        except Exception:
            document_name = ""
        try:
            full_name = str(document.FullName or "").strip()
        except Exception:
            full_name = ""

        try:
            raw_text = document.Content.Text
        except Exception as exc:
            raise WordReaderError(
                "读取 Word 正文失败，文档可能处于受保护视图或正在被其他操作占用。"
            ) from exc

        if not isinstance(raw_text, str):
            raise WordReaderError("Word 返回了无法识别的内容。")
        text = clean_word_text(raw_text)
        if not text.strip():
            raise WordReaderError("当前 Word 文档没有可读取的文字内容。")
        return ActiveWordDocument(
            text=text,
            name=document_name or full_name,
            full_name=full_name,
        )
    except WordReaderError:
        raise
    except Exception as exc:
        # 典型异常包括 RPC 服务器不可用、Word 忙、权限不足等。
        raise WordReaderError(
            f"读取 Word 失败：{exc}。请确认 Word 已正常打开文档后重试。"
        ) from exc
    finally:
        if initialized:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass


def read_active_word_document() -> str:
    """兼容旧调用：只返回当前 Word 文档正文。"""
    return read_active_word_document_info().text
