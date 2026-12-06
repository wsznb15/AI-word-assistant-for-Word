"""论文实时写作助手启动入口。

运行方式：
    python main.py

启动流程：
1. 读取/生成 config.ini；
2. 初始化日志；
3. 创建本地加密器（若开启加密但缺少依赖/口令，会弹窗说明而不是崩溃）；
4. 创建 tkinter 主窗口；
5. 进入事件循环。

所有启动异常都会尽量以中文弹窗提示，并写入日志。
"""

from __future__ import annotations

import ctypes
import logging
import sys
import traceback
from pathlib import Path
from tkinter import Tk, messagebox

from paper_assistant import __app_name__, __version__
from paper_assistant.config import AppConfig
from paper_assistant.crypto import CipherError, LocalCipher
from paper_assistant.gui import PaperAssistantApp
from paper_assistant.logging_setup import setup_logging
from paper_assistant.paths import application_dir, is_dir_writable, user_data_dir
from paper_assistant.storage import StorageError
from paper_assistant.versions import VersionError


def _enable_windows_dpi_awareness() -> None:
    """尽可能启用高 DPI 感知，避免 Windows 缩放下字体发虚。"""
    if not sys.platform.startswith("win"):
        return
    try:
        # 1 = PROCESS_SYSTEM_DPI_AWARE，兼容性较好。
        ctypes.windll.shcore.SetProcessDpiAwareness(1)  # type: ignore[attr-defined]
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()  # type: ignore[attr-defined]
        except Exception:
            pass


def _fatal_dialog(title: str, message: str, logger: logging.Logger | None = None) -> None:
    """启动失败时用最小依赖弹出错误，不再次触发 GUI 初始化。"""
    if logger is not None:
        logger.exception("%s：%s", title, message)
    try:
        root = Tk()
        root.withdraw()
        messagebox.showerror(title, message, parent=root)
        root.destroy()
    except Exception:
        # 如果连 tkinter 都不可用，至少输出到终端。
        print(f"[{title}] {message}", file=sys.stderr)


def _run_self_test() -> int:
    """检查打包后的可选依赖和资源是否完整。

    用法（对 exe 同样有效）：

        PaperAssistant.exe --self-test

    结果写入 exe 同级的 ``self_test_result.json``。正常使用不需要该参数。
    """
    import importlib.metadata
    import json
    import tempfile
    from pathlib import Path as _Path

    from paper_assistant.crypto import LocalCipher
    from paper_assistant.paths import resource_path
    from paper_assistant.storage import build_docx_bytes, read_docx_text

    checks: dict[str, dict[str, object]] = {}

    def run_check(name: str, func: object) -> None:
        try:
            detail = func()  # type: ignore[operator]
            checks[name] = {"ok": True, "detail": str(detail)}
        except Exception as exc:
            checks[name] = {"ok": False, "error": f"{type(exc).__name__}: {exc}"}

    def check_tkinter() -> str:
        import tkinter as _tk

        root = _tk.Tk()
        root.withdraw()
        icon = resource_path("assets", "paper_assistant.ico")
        if icon.exists():
            root.iconbitmap(default=str(icon))
        root.update_idletasks()
        root.destroy()
        return f"tkinter ok; icon={icon}"

    def check_docx() -> str:
        data = build_docx_bytes("摘要\n这是打包自检。\n\n1 引言\n正文。")
        with tempfile.TemporaryDirectory() as temp_dir:
            path = _Path(temp_dir) / "selftest.docx"
            path.write_bytes(data)
            text = read_docx_text(path)
        if "打包自检" not in text:
            raise RuntimeError("DOCX 读回内容不匹配")
        return f"python-docx/lxml ok; {len(data)} bytes"

    def check_doc_watch() -> str:
        from paper_assistant.docx_text import read_text_from_bytes
        from paper_assistant.docx_watch import (
            DocxWatchMonitor,
            find_open_docx,
            validate_docx_watch_path,
        )
        from paper_assistant.wps_backup import (
            WpsBackupWatcher,
            parse_backup_filename,
        )

        data = build_docx_bytes("文件监视自检。")
        if "文件监视自检" not in read_text_from_bytes(data):
            raise RuntimeError("docx_text 读回内容不匹配")
        if not callable(getattr(DocxWatchMonitor, "poll_once", None)):
            raise RuntimeError("DocxWatchMonitor 未正确打包")
        if not callable(getattr(WpsBackupWatcher, "poll_once", None)):
            raise RuntimeError("WpsBackupWatcher 未正确打包")
        parsed = parse_backup_filename(
            "自检.docx." + "A" * 32 + ".20261203100000000.wps"
        )
        if parsed is None:
            raise RuntimeError("WPS 备份文件名解析失败")

        with tempfile.TemporaryDirectory() as temp_dir:
            root = _Path(temp_dir)
            target = root / "自检文档.docx"
            target.write_bytes(data)
            lock = root / ("~$" + target.name[2:])
            lock.write_bytes(b"")
            if find_open_docx([root]) != target:
                raise RuntimeError("~$ 锁文件检测失败")

            wps = root / "自检文档.wps"
            wps.write_bytes(data)
            if validate_docx_watch_path(wps, allow_wps=False) == "":
                raise RuntimeError(".wps 在未开启实验支持时不应通过校验")
            if validate_docx_watch_path(wps, allow_wps=True):
                raise RuntimeError(".wps 实验支持校验失败")
            if "文件监视自检" not in read_text_from_bytes(wps.read_bytes()):
                raise RuntimeError(".wps zip 读取失败")

        return "docx_text/docx_watch/wps_backup/锁文件检测 ok"

    def check_crypto() -> str:
        cipher = LocalCipher(True, "self-test-passphrase")
        encrypted = cipher.encrypt_text("论文加密自检")
        decrypted = cipher.decrypt_text(encrypted)
        if decrypted != "论文加密自检":
            raise RuntimeError("加解密结果不一致")
        return "cryptography/Fernet ok"

    def check_pywin32() -> str:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore

        # 不连接 Word，仅确认关键 COM 模块和 DLL 已打包。
        if not callable(getattr(pythoncom, "CoInitialize", None)):
            raise RuntimeError("pythoncom.CoInitialize 不可用")
        if not callable(getattr(win32com.client, "Dispatch", None)):
            raise RuntimeError("win32com.client.Dispatch 不可用")
        return "pywin32 COM imports ok"

    def check_anthropic() -> str:
        import anthropic

        anthropic.Anthropic(api_key="sk-ant-self-test")
        version = importlib.metadata.version("anthropic")
        return f"anthropic {version} ok"

    def check_requests() -> str:
        import requests

        return f"requests {requests.__version__} ok"

    def check_word_sync() -> str:
        from paper_assistant.word_sync import (
            WordSyncMonitor,
            normalize_document_key,
        )

        if normalize_document_key("C:\\Papers\\A.docx") != normalize_document_key(
            "c:\\papers\\a.docx"
        ):
            raise RuntimeError("Word 文档锁定键规范化失败")
        if not callable(getattr(WordSyncMonitor, "poll_once", None)):
            raise RuntimeError("WordSyncMonitor 未正确打包")
        return "Word 后台同步模块与 pywin32 接口 ok"

    def check_storage() -> str:
        import logging

        from paper_assistant.config import AppConfig
        from paper_assistant.storage import StorageManager
        from paper_assistant.versions import VersionManager

        with tempfile.TemporaryDirectory() as temp_dir:
            root = _Path(temp_dir)
            config = AppConfig(
                config_path=root / "config.ini",
                data_dir=str(root / "data"),
                save_docx=True,
                save_txt=True,
                save_json=True,
            )
            config.validate()
            logger = logging.getLogger("paper-assistant-selftest")
            logger.handlers.clear()
            logger.addHandler(logging.NullHandler())
            logger.propagate = False
            cipher = LocalCipher(False)
            storage = StorageManager(config, cipher, logger)
            versions = VersionManager(config, cipher, logger)
            text = "摘要\n打包保存自检。\n\n1 引言\n正文。"
            saved = storage.save_document(
                text, source="selftest", document_name="自检文档.docx"
            )
            if not saved.success:
                raise RuntimeError("；".join(saved.errors))
            loaded = storage.load_current()
            if loaded.text != text:
                raise RuntimeError("保存后读回内容不一致")
            if loaded.metadata.get("document_name") != "自检文档.docx":
                raise RuntimeError("来源文档名未写入 current.json")
            record = versions.create_version(
                text, source="selftest", document_name="自检文档.docx"
            )
            if record is None or versions.get_version(record.version_id).text != text:
                raise RuntimeError("版本快照自检失败")
            if record.document_name != "自检文档.docx":
                raise RuntimeError("来源文档名未写入版本记录")
            delete_result = versions.delete_versions([record.version_id])
            if delete_result.deleted_count != 1 or versions.count != 0:
                raise RuntimeError("版本删除自检失败")
            remaining = list((root / "data" / "versions").glob("v_*.json"))
            if remaining:
                raise RuntimeError("版本快照文件未被删除")
        return "保存/读取/DOCX/版本删除/备份路径 ok"

    run_check("tkinter", check_tkinter)
    run_check("docx", check_docx)
    run_check("doc_watch", check_doc_watch)
    run_check("cryptography", check_crypto)
    run_check("pywin32", check_pywin32)
    run_check("anthropic", check_anthropic)
    run_check("requests", check_requests)
    run_check("word_sync", check_word_sync)
    run_check("storage", check_storage)

    def check_icon() -> str:
        icon = resource_path("assets", "paper_assistant.ico")
        if not icon.exists():
            raise FileNotFoundError(icon)
        return str(icon)

    run_check("icon", check_icon)

    report = {
        "frozen": bool(getattr(sys, "frozen", False)),
        "executable": sys.executable,
        "application_dir": str(application_dir()),
        "success": all(item.get("ok") for item in checks.values()),
        "checks": checks,
    }
    # 程序目录只读时（例如放在 Program Files）仍要能为当前用户写自检结果。
    result_dir = application_dir()
    if not is_dir_writable(result_dir):
        try:
            result_dir = user_data_dir()
            result_dir.mkdir(parents=True, exist_ok=True)
        except OSError:
            result_dir = None  # type: ignore[assignment]
    target = result_dir / "self_test_result.json" if result_dir else None
    if target is not None:
        try:
            target.write_text(
                json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8"
            )
        except OSError:
            pass
    return 0 if report["success"] else 1


def _select_config(app_dir: Path) -> tuple[AppConfig, Path]:
    """选择配置文件；程序目录不可写时回退到当前用户目录。

    这样放在 Program Files 等普通用户不可写的目录时，不需要以管理员身份
    运行也能保存配置、日志和论文数据。
    """
    config_path = app_dir / "config.ini"
    if is_dir_writable(app_dir):
        return AppConfig.load(config_path), config_path

    fallback_dir = user_data_dir()
    fallback_dir.mkdir(parents=True, exist_ok=True)
    fallback_config = fallback_dir / "config.ini"
    if fallback_config.exists():
        return AppConfig.load(fallback_config), fallback_config
    if config_path.exists():
        config = AppConfig.load(config_path)
        config.config_path = fallback_config
        config.data_dir = "data"
        config.issues.append(
            f"程序目录不可写，配置与数据已自动切换到：{fallback_dir}"
            "（原程序目录中的论文数据不会自动复制，可在设置中迁移）"
        )
        try:
            config.save()
        except OSError as exc:
            config.issues.append(f"回退配置写入失败：{exc}")
        return config, fallback_config

    config = AppConfig(config_path=fallback_config)
    config.save()
    config.issues.append(
        f"程序目录不可写，已创建用户配置与数据目录：{fallback_dir}"
    )
    return config, fallback_config


def main() -> int:
    _enable_windows_dpi_awareness()
    if "--self-test" in sys.argv:
        return _run_self_test()

    # 源码运行时是项目根目录；exe 运行时是 exe 所在目录。
    # 这样打包后的 config.ini 与 data/ 不会写进 PyInstaller 临时解压目录。
    app_dir = application_dir()
    try:
        config, config_path = _select_config(app_dir)
    except Exception as exc:
        _fatal_dialog(
            "无法读取配置",
            f"读取或创建 config.ini 失败：\n{exc}\n\n"
            f"程序目录：{app_dir}\n"
            f"用户数据目录：{user_data_dir()}",
        )
        return 1

    try:
        logger = setup_logging(config)
    except Exception as exc:
        _fatal_dialog(
            "无法初始化日志",
            f"无法在数据目录中创建日志文件：\n{exc}\n\n"
            f"数据目录：{config.resolved_data_dir}\n"
            "请检查目录权限，或在 config.ini 中修改 data_dir。",
        )
        return 1

    logger.info("%s v%s 正在启动", __app_name__, __version__)
    logger.info("配置：%s；数据目录：%s", config_path, config.resolved_data_dir)
    for issue in config.issues:
        logger.warning("配置提示：%s", issue)

    # 加密器在 Tk 之前创建；失败时给出可执行的修复说明。
    try:
        cipher = LocalCipher.from_config(config)
    except CipherError as exc:
        logger.exception("加密初始化失败")
        _fatal_dialog(
            "加密初始化失败",
            f"{exc}\n\n"
            "如果你暂时不需要加密，可将 config.ini 的\n"
            "[security] encryption_enabled 改为 false 后重启。",
            logger,
        )
        return 1
    except Exception as exc:
        logger.exception("加密初始化出现未预期异常")
        _fatal_dialog("加密初始化失败", f"未预期错误：{exc}", logger)
        return 1

    root: Tk | None = None
    try:
        root = Tk()

        def report_callback_exception(
            exc_type: type[BaseException],
            exc_value: BaseException,
            exc_tb: object,
        ) -> None:
            """兜底处理 tkinter 回调中的异常，避免只打印到控制台。"""
            logger.error(
                "界面回调发生未处理异常",
                exc_info=(exc_type, exc_value, exc_tb),  # type: ignore[arg-type]
            )
            try:
                messagebox.showerror(
                    "操作失败",
                    "界面操作出现异常，程序仍可继续使用。\n"
                    f"错误：{exc_value}\n\n详细堆栈已写入日志：\n"
                    f"{config.resolved_data_dir / 'logs' / 'app.log'}",
                    parent=root,
                )
            except Exception:
                pass

        root.report_callback_exception = report_callback_exception  # type: ignore[method-assign]
        # 先隐藏窗口，等控件构建完成后再显示，避免闪烁。
        root.withdraw()
        PaperAssistantApp(root, config, cipher, logger)
        root.deiconify()
        root.mainloop()
        return 0
    except (StorageError, VersionError) as exc:
        # 本地文件存在但无法读取时停止启动，避免空稿覆盖原稿。
        logger.exception("本地论文数据读取失败")
        _fatal_dialog(
            "文稿读取失败",
            f"{exc}\n\n"
            "程序没有修改或覆盖任何文件。请检查：\n"
            "1. config.ini 的 [security] 加密开关与口令是否与原有数据一致；\n"
            "2. 是否误删或移动了数据目录；\n"
            "3. 可从 data/backups/ 或 data/versions/ 手动恢复。",
            logger,
        )
        return 1
    except Exception as exc:
        logger.exception("应用启动/运行失败")
        detail = traceback.format_exc(limit=6)
        _fatal_dialog(
            "程序启动失败",
            f"{exc}\n\n详细信息已写入日志：\n"
            f"{config.resolved_data_dir / 'logs' / 'app.log'}\n\n{detail}",
            logger,
        )
        return 1
    finally:
        if root is not None:
            try:
                if root.winfo_exists():
                    root.destroy()
            except Exception:
                pass


if __name__ == "__main__":
    sys.exit(main())
