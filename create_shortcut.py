"""在 Windows 桌面创建“论文实时写作助手”快捷方式。

用法（项目虚拟环境已就绪时）：

    .venv\\Scripts\\python.exe create_shortcut.py

如果以后移动了项目目录、删除/重建了 .venv，或误删了桌面快捷方式，
重新运行本脚本即可修复。脚本只依赖 pywin32，不会修改论文数据。
"""

from __future__ import annotations

import sys
from pathlib import Path

SHORTCUT_NAME = "论文实时写作助手"


def main() -> int:
    if not sys.platform.startswith("win"):
        print("本脚本仅支持 Windows。")
        return 1

    try:
        import win32com.client
        from win32com.shell import shell, shellcon
    except ImportError:
        print("缺少 pywin32。请先执行：")
        print(r".venv\Scripts\python.exe -m pip install pywin32")
        return 1

    project_dir = Path(__file__).resolve().parent
    pythonw = project_dir / ".venv" / "Scripts" / "pythonw.exe"
    main_script = project_dir / "main.py"
    icon = project_dir / "assets" / "paper_assistant.ico"

    missing = [
        str(path)
        for path in (pythonw, main_script, icon)
        if not path.exists()
    ]
    if missing:
        print("无法创建快捷方式，缺少以下文件：")
        for item in missing:
            print("  -", item)
        print("\n请先创建虚拟环境并安装依赖：")
        print(r"  python -m venv .venv")
        print(r"  .venv\Scripts\python.exe -m pip install -r requirements.txt")
        return 1

    try:
        desktop = Path(
            shell.SHGetFolderPath(
                0, shellcon.CSIDL_DESKTOPDIRECTORY, None, 0
            )
        )
    except Exception:
        desktop = Path.home() / "Desktop"

    shortcut_path = desktop / f"{SHORTCUT_NAME}.lnk"
    shell_com = win32com.client.Dispatch("WScript.Shell")
    shortcut = shell_com.CreateShortcut(str(shortcut_path))
    shortcut.TargetPath = str(pythonw)
    shortcut.Arguments = f'"{main_script}"'
    shortcut.WorkingDirectory = str(project_dir)
    shortcut.IconLocation = f"{icon},0"
    shortcut.Description = "论文实时写作助手 - 本地保存、版本管理、AI 辅助写作"
    shortcut.WindowStyle = 1
    shortcut.Save()

    if not shortcut_path.exists():
        print("快捷方式创建失败，请检查桌面目录写入权限。")
        return 1

    print("快捷方式已创建：")
    print(" ", shortcut_path)
    print("\n双击桌面的“论文实时写作助手”即可启动。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
