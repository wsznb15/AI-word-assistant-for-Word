"""源码运行与 PyInstaller 打包运行时的路径工具。

两种运行方式的区别：
- 源码：项目根目录 = paper_assistant 的上一级，config.ini 和 data/ 在项目根目录；
- 打包后的 exe：config.ini、data/ 放在 exe 同级目录，便于用户修改和备份；
  只读资源（如图标）从 PyInstaller 解压目录 sys._MEIPASS 中读取。

这样 exe 可以放在任意文件夹，配置和数据始终跟随 exe，而不是写进临时
解压目录（那个目录在程序退出后会被清理）。
"""

from __future__ import annotations

import os
import sys
import tempfile
from pathlib import Path


def is_frozen() -> bool:
    """当前是否为 PyInstaller 打包后的运行环境。"""
    return bool(getattr(sys, "frozen", False))


def application_dir() -> Path:
    """返回可持久化文件的目录。

    - exe：exe 所在目录；
    - 源码：项目根目录。
    """
    if is_frozen():
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def resource_path(*parts: str) -> Path:
    """返回打包资源的真实路径。

    PyInstaller 的 onefile 模式会把 assets 等资源解压到临时目录
    ``sys._MEIPASS``；源码运行时则直接使用项目目录。
    """
    base = getattr(sys, "_MEIPASS", None)
    root = Path(base) if base else application_dir()
    return root.joinpath(*parts)


def is_dir_writable(path: str | Path) -> bool:
    """检查目录能否由当前普通用户写入（不依赖管理员权限）。

    只创建一个短生命周期的临时文件，不写入配置或论文数据。
    """
    target = Path(path)
    try:
        target.mkdir(parents=True, exist_ok=True)
        with tempfile.NamedTemporaryFile(
            dir=target, prefix=".paper-assistant-write-test-", delete=True
        ):
            return True
    except OSError:
        return False


def user_data_dir() -> Path:
    """返回当前用户可写的本地数据目录，用于程序目录只读时的回退。"""
    base = os.environ.get("LOCALAPPDATA")
    root = Path(base) if base else Path.home() / "AppData" / "Local"
    return root / "论文实时写作助手"
