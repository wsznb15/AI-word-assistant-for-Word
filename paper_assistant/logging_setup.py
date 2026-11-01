"""日志初始化与 AI 调用审计。

日志文件位置：``<数据目录>/logs/app.log``，按大小自动轮转。
AI 调用另写一份 JSONL 审计记录 ``logs/ai_calls.jsonl``，只记录：
时间、操作类型、模型、输入/输出字符数、耗时、成功状态和文本哈希。

不在日志中记录 API Key，也不把完整论文内容写入日志；修改日志只包含
一小段变化预览，便于排查“什么时候保存了什么”。
"""

from __future__ import annotations

import json
import logging
import threading
import time
from logging.handlers import RotatingFileHandler
from pathlib import Path

from .config import AppConfig
from .utils import ensure_dir, sha256_text

_LOGGER_NAME = "paper_assistant"
_ai_log_lock = threading.Lock()


def setup_logging(config: AppConfig) -> logging.Logger:
    """创建应用日志器。

    重复调用时会先移除旧处理器，避免测试或重载配置时重复输出。
    """
    log_dir = ensure_dir(config.resolved_data_dir / "logs")
    logger = logging.getLogger(_LOGGER_NAME)
    logger.setLevel(logging.INFO)
    logger.propagate = False

    for handler in list(logger.handlers):
        logger.removeHandler(handler)
        try:
            handler.close()
        except Exception:
            pass

    formatter = logging.Formatter(
        fmt="%(asctime)s | %(levelname)-7s | %(threadName)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    file_handler = RotatingFileHandler(
        log_dir / "app.log",
        maxBytes=5 * 1024 * 1024,
        backupCount=5,
        encoding="utf-8",
    )
    file_handler.setFormatter(formatter)
    file_handler.setLevel(logging.INFO)
    logger.addHandler(file_handler)

    console_handler = logging.StreamHandler()
    console_handler.setFormatter(formatter)
    console_handler.setLevel(logging.INFO)
    logger.addHandler(console_handler)

    logger.info("=" * 60)
    logger.info("日志系统启动；数据目录=%s", config.resolved_data_dir)
    return logger


def get_logger() -> logging.Logger:
    """获取应用日志器；如果尚未初始化则返回默认日志器。"""
    return logging.getLogger(_LOGGER_NAME)


def log_ai_call(
    log_dir: Path,
    *,
    action: str,
    model: str,
    provider: str,
    input_text: str,
    output_text: str = "",
    elapsed_seconds: float = 0.0,
    success: bool,
    error: str = "",
    section: str = "",
) -> None:
    """追加一条 AI 调用审计记录。

    写入失败不能影响主业务流程，因此所有异常都被吞掉；主日志仍会由
    调用方记录。JSONL 每行一个独立 JSON，便于后续用 Excel / pandas 分析。
    """
    record = {
        "time": time.strftime("%Y-%m-%d %H:%M:%S"),
        "action": action,
        "provider": provider,
        "model": model,
        "section": section,
        "input_chars": len(input_text),
        "output_chars": len(output_text),
        "input_sha256": sha256_text(input_text),
        "output_sha256": sha256_text(output_text) if output_text else "",
        "elapsed_seconds": round(elapsed_seconds, 3),
        "success": success,
        "error": error[:500],
    }
    try:
        log_dir = ensure_dir(Path(log_dir))
        with _ai_log_lock:
            with (log_dir / "ai_calls.jsonl").open("a", encoding="utf-8") as fp:
                fp.write(json.dumps(record, ensure_ascii=False) + "\n")
    except OSError:
        # 日志写入失败不应中断 AI 结果展示。
        pass
