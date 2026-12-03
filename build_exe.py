"""构建 Windows 单文件 exe。

用法（在项目根目录）：

    .venv\\Scripts\\python.exe build_exe.py

构建后会生成：
    dist/论文实时写作助手.exe
    dist/config.example.ini
    dist/README.md
    dist/版本信息.txt

注意：
- 不复制项目根目录的 config.ini，避免把本地 API Key 打包/发布给别人；
- 若 dist/config.ini 已存在则保留，方便重复构建时保留使用者配置。
"""

from __future__ import annotations

import hashlib
import importlib.util
import shutil
import subprocess
import sys
import time
from pathlib import Path

from paper_assistant import __version__


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as fp:
        for chunk in iter(lambda: fp.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def main() -> int:
    project_dir = Path(__file__).resolve().parent
    spec_path = project_dir / "paper_assistant.spec"
    dist_dir = project_dir / "dist"
    build_dir = project_dir / "build"
    work_dir = build_dir / "pyinstaller"
    exe_path = dist_dir / "论文实时写作助手.exe"

    if not sys.platform.startswith("win"):
        print("当前打包脚本面向 Windows。")
        return 1
    if importlib.util.find_spec("PyInstaller") is None:
        print("未安装 PyInstaller。请先执行：")
        print(r"  .venv\Scripts\python.exe -m pip install -r requirements-build.txt")
        return 1
    if not spec_path.exists():
        print("缺少 paper_assistant.spec。")
        return 1

    # 清理上一次构建产物（保留可能已经填好 API Key 的 dist/config.ini）。
    if work_dir.exists():
        shutil.rmtree(work_dir, ignore_errors=True)
    if exe_path.exists():
        exe_path.unlink()

    command = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--clean",
        "--noconfirm",
        "--workpath",
        str(work_dir),
        "--distpath",
        str(dist_dir),
        str(spec_path),
    ]
    print("开始构建 exe……")
    started = time.time()
    try:
        subprocess.run(command, cwd=project_dir, check=True)
    except subprocess.CalledProcessError as exc:
        print(f"\n构建失败，退出码：{exc.returncode}")
        return exc.returncode or 1
    except KeyboardInterrupt:
        print("\n已取消构建。")
        return 130

    if not exe_path.exists():
        print(f"构建结束但未找到目标文件：{exe_path}")
        return 1

    # 分发辅助文件：配置模板、README、版本信息。
    dist_dir.mkdir(parents=True, exist_ok=True)
    example_src = project_dir / "config.example.ini"
    if example_src.exists():
        shutil.copy2(example_src, dist_dir / "config.example.ini")
        user_config = dist_dir / "config.ini"
        if not user_config.exists():
            shutil.copy2(example_src, user_config)

    readme_src = project_dir / "README.md"
    if readme_src.exists():
        shutil.copy2(readme_src, dist_dir / "README.md")

    size_mb = exe_path.stat().st_size / (1024 * 1024)
    digest = sha256_file(exe_path)
    elapsed = time.time() - started
    info = (
        "论文实时写作助手 - Windows 便携版\n"
        "================================\n"
        f"构建时间：{time.strftime('%Y-%m-%d %H:%M:%S')}\n"
        f"程序版本：{__version__}\n"
        f"文件：{exe_path.name}\n"
        f"大小：{size_mb:.2f} MB\n"
        f"SHA-256：{digest}\n"
        f"构建耗时：{elapsed:.1f} 秒\n\n"
        "使用：双击 exe。首次运行会在同一目录生成 config.ini 和 data/。\n"
        "API Key 请在 config.ini 的 [ai] 段填写，或用界面设置页填写。\n"
        "分发时不要带上自己的 config.ini 和 data/（含私人论文与密钥）。\n"
    )
    (dist_dir / "版本信息.txt").write_text(info, encoding="utf-8-sig")

    print("\n构建完成：")
    print(f"  {exe_path}")
    print(f"  大小：{size_mb:.2f} MB")
    print(f"  SHA-256：{digest}")
    print(f"  配置模板：{dist_dir / 'config.example.ini'}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
