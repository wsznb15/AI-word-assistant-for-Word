"""源码运行与 PyInstaller 打包运行时的路径工具。

两种运行方式的区别：
- 源码：项目根目录 = paper_assistant 的上一级，config.ini 和 data/ 在项目根目录；
- 打包后的 exe：config.ini、data/ 放在 exe 同级目录，便于用户修改和备份；
  只读资源（如图标）从 PyInstaller 解压目录 sys._MEIPASS 中读取。

这样 exe 可以放在任意文件夹，配置和数据始终跟随 exe，而不是写进临时
解压目录（那个目录在程序退出后会被清理）。
"""

from __future__ import annotations

import sys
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
