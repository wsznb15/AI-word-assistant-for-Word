"""AI 接口的离线测试：提示词、配置检查与响应解析。"""

from __future__ import annotations

import importlib.util
import logging
import os
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, patch

from paper_assistant.ai import (
    AIClient,
    AIConfigurationError,
    AIInputError,
    AI_ACTIONS,
    build_prompt,
    clean_ai_output,
    _supports_adaptive_thinking,
)
from paper_assistant.config import AppConfig


def logger() -> logging.Logger:
    log = logging.getLogger("ai-offline-test")
    log.handlers.clear()
    log.addHandler(logging.NullHandler())
    log.propagate = False
    return log


class AIOfflineTests(unittest.TestCase):
    def test_all_actions_build_prompt(self) -> None:
        self.assertEqual(len(AI_ACTIONS), 8)
        for action in AI_ACTIONS:
            prompt = build_prompt(action, "论文正文", "研究方法", "不要改变数据")
            self.assertIn(action, prompt)
            self.assertIn("论文正文", prompt)
            self.assertIn("研究方法", prompt)
            self.assertIn("<<<TEXT_START>>>", prompt)
        self.assertIn("不得虚构", build_prompt("生成文献句子", "正文"))

    def test_unknown_action_rejected(self) -> None:
        with self.assertRaises(AIInputError):
            build_prompt("不存在的操作", "正文")

    def test_clean_code_fence(self) -> None:
        self.assertEqual(clean_ai_output("```text\n润色结果\n```"), "润色结果")
        self.assertEqual(clean_ai_output("  普通结果\n"), "普通结果")

    def test_adaptive_thinking_detection(self) -> None:
        self.assertTrue(_supports_adaptive_thinking("claude-opus-5-5"))
        self.assertTrue(_supports_adaptive_thinking("claude-sonnet-4-6"))
        self.assertFalse(_supports_adaptive_thinking("claude-3-5-sonnet"))

    def test_missing_api_key_is_friendly(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            config = AppConfig(
                config_path=Path(temp_dir) / "config.ini",
                provider="anthropic",
                api_key="",
                data_dir=temp_dir,
            )
            clean_env = {
                key: value
                for key, value in os.environ.items()
                if key not in {"ANTHROPIC_API_KEY", "ANTHROPIC_AUTH_TOKEN"}
            }
            with patch.dict(os.environ, clean_env, clear=True):
                client = AIClient(config, logger(), Path(temp_dir) / "logs")
                with self.assertRaises(AIConfigurationError):
                    client.ensure_ready()

    def test_local_openai_endpoint_can_omit_api_key(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            config = AppConfig(
                config_path=Path(temp_dir) / "config.ini",
                provider="openai_compatible",
                api_key="",
                base_url="http://127.0.0.1:11434/v1",
                model="local-model",
                data_dir=temp_dir,
            )
            clean_env = {
                key: value
                for key, value in os.environ.items()
                if key not in {"PAPER_ASSISTANT_API_KEY", "OPENAI_API_KEY"}
            }
            with patch.dict(os.environ, clean_env, clear=True):
                client = AIClient(config, logger(), Path(temp_dir) / "logs")
                client.ensure_ready()  # 不应抛错

    @unittest.skipUnless(
        importlib.util.find_spec("anthropic") is not None, "未安装 anthropic"
    )
    def test_anthropic_response_parsing_without_network(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            config = AppConfig(
                config_path=Path(temp_dir) / "config.ini",
                provider="anthropic",
                api_key="fake-key",
                model="claude-opus-5-5",
                fallback_model="claude-opus-4-8",
                anthropic_fallbacks=True,
                data_dir=temp_dir,
            )
            response = SimpleNamespace(
                stop_reason="end_turn",
                content=[SimpleNamespace(type="text", text="Claude 返回的正文。")],
                usage=SimpleNamespace(input_tokens=12, output_tokens=8),
            )
            fake_client = SimpleNamespace(
                messages=SimpleNamespace(create=Mock(return_value=response)),
                beta=SimpleNamespace(
                    messages=SimpleNamespace(create=Mock(return_value=response))
                ),
            )
            with patch("anthropic.Anthropic", return_value=fake_client):
                client = AIClient(config, logger(), Path(temp_dir) / "logs")
                result = client.process("改写", "原文", section="结果")
            self.assertEqual(result.text, "Claude 返回的正文。")
            kwargs = fake_client.beta.messages.create.call_args.kwargs
            self.assertEqual(kwargs["model"], "claude-opus-5-5")
            self.assertEqual(kwargs["fallbacks"], [{"model": "claude-opus-4-8"}])
            self.assertIn("thinking", kwargs)
            self.assertNotIn("temperature", kwargs)

    @unittest.skipUnless(
        importlib.util.find_spec("requests") is not None, "未安装 requests"
    )
    def test_openai_compatible_response_parsing(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            config = AppConfig(
                config_path=Path(temp_dir) / "config.ini",
                provider="openai_compatible",
                api_key="fake-key",
                base_url="https://example.invalid/v1",
                model="test-model",
                data_dir=temp_dir,
                max_tokens=512,
                timeout=10,
            )
            response = Mock()
            response.status_code = 200
            response.json.return_value = {
                "choices": [
                    {
                        "message": {"content": "这是模型输出。"},
                        "finish_reason": "stop",
                    }
                ],
                "usage": {"total_tokens": 10},
            }
            with patch("requests.post", return_value=response) as post:
                client = AIClient(config, logger(), Path(temp_dir) / "logs")
                result = client.process("学术润色", "待润色文本", section="引言")
            self.assertEqual(result.text, "这是模型输出。")
            self.assertFalse(result.truncated)
            called_url = post.call_args.args[0]
            self.assertEqual(called_url, "https://example.invalid/v1/chat/completions")
            payload = post.call_args.kwargs["json"]
            self.assertEqual(payload["model"], "test-model")
            self.assertIn("temperature", payload)
            self.assertIn("Authorization", post.call_args.kwargs["headers"])

    @unittest.skipUnless(
        importlib.util.find_spec("requests") is not None, "未安装 requests"
    )
    def test_truncated_output_flag(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            config = AppConfig(
                config_path=Path(temp_dir) / "config.ini",
                provider="openai_compatible",
                api_key="fake-key",
                base_url="https://example.invalid/v1",
                model="test-model",
                data_dir=temp_dir,
            )
            response = Mock()
            response.status_code = 200
            response.json.return_value = {
                "choices": [
                    {
                        "message": {"content": "被截断内容"},
                        "finish_reason": "length",
                    }
                ]
            }
            with patch("requests.post", return_value=response):
                client = AIClient(config, logger(), Path(temp_dir) / "logs")
                result = client.process("精简", "正文")
            self.assertTrue(result.truncated)


if __name__ == "__main__":
    unittest.main()
