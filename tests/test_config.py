"""配置读写测试。"""

from __future__ import annotations

import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from paper_assistant.config import (
    AUTOSAVE_INTERVAL_PRESETS,
    AppConfig,
    autosave_interval_choices,
)


class ConfigTests(unittest.TestCase):
    def test_generate_load_and_relative_data_dir(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            config_path = Path(temp_dir) / "config.ini"
            config = AppConfig(config_path=config_path, data_dir="my_data")
            config.save()
            self.assertTrue(config_path.exists())

            loaded = AppConfig.load(config_path)
            self.assertEqual(loaded.data_dir, "my_data")
            self.assertEqual(loaded.resolved_data_dir, Path(temp_dir) / "my_data")
            self.assertEqual(loaded.provider, "anthropic")
            self.assertEqual(loaded.model, "claude-opus-5-5")
            self.assertTrue(loaded.word_sync_enabled)
            self.assertEqual(loaded.word_sync_poll_ms, 2000)
            self.assertIn("[word_sync]", config_path.read_text(encoding="utf-8-sig"))

    def test_invalid_values_are_clamped(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            config_path = Path(temp_dir) / "config.ini"
            config_path.write_text(
                """
[app]
autosave_interval = 1
max_versions = 1
[clipboard]
mode = nonsense
poll_interval_ms = 10
min_chars = -4
[word_sync]
enabled = true
poll_interval_ms = 1
[storage]
save_txt = false
save_docx = false
save_json = false
max_backups = 0
[ai]
provider = unknown
temperature = 99
max_tokens = 2
timeout = 1
max_input_chars = 5
[security]
encryption_enabled = false
""".strip(),
                encoding="utf-8",
            )
            loaded = AppConfig.load(config_path)
            self.assertGreaterEqual(loaded.autosave_interval, 5)
            self.assertGreaterEqual(loaded.max_versions, 10)
            self.assertEqual(loaded.clipboard_mode, "auto")
            self.assertGreaterEqual(loaded.clipboard_poll_ms, 200)
            self.assertGreaterEqual(loaded.clipboard_min_chars, 1)
            self.assertTrue(loaded.word_sync_enabled)
            self.assertGreaterEqual(loaded.word_sync_poll_ms, 500)
            self.assertTrue(loaded.save_txt)
            self.assertEqual(loaded.provider, "anthropic")
            self.assertLessEqual(loaded.temperature, 2.0)
            self.assertGreaterEqual(loaded.max_tokens, 256)
            self.assertGreaterEqual(loaded.timeout, 10)
            self.assertGreaterEqual(loaded.max_input_chars, 500)
            self.assertTrue(loaded.issues)

    def test_api_key_environment_fallback(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            config_path = Path(temp_dir) / "config.ini"
            config = AppConfig(config_path=config_path, provider="openai_compatible")
            clean = {
                key: value
                for key, value in os.environ.items()
                if key not in {"PAPER_ASSISTANT_API_KEY", "OPENAI_API_KEY"}
            }
            with patch.dict(os.environ, clean, clear=True):
                self.assertEqual(config.effective_api_key, "")
                os.environ["PAPER_ASSISTANT_API_KEY"] = "test-key"
                self.assertEqual(config.effective_api_key, "test-key")

    def test_autosave_interval_five_and_ten_are_preserved(self) -> None:
        for seconds in (5, 10):
            with self.subTest(seconds=seconds), tempfile.TemporaryDirectory() as temp_dir:
                config_path = Path(temp_dir) / "config.ini"
                config = AppConfig(
                    config_path=config_path,
                    autosave_interval=seconds,
                )
                config.validate()
                self.assertEqual(config.autosave_interval, seconds)
                config.save()
                reloaded = AppConfig.load(config_path)
                self.assertEqual(reloaded.autosave_interval, seconds)

    def test_autosave_interval_choices(self) -> None:
        self.assertIn(5, AUTOSAVE_INTERVAL_PRESETS)
        self.assertIn(10, AUTOSAVE_INTERVAL_PRESETS)
        self.assertTrue(
            all(5 <= value <= 3600 for value in AUTOSAVE_INTERVAL_PRESETS)
        )
        self.assertEqual(autosave_interval_choices(20), [5, 10, 20, 30, 60])
        self.assertEqual(
            autosave_interval_choices(15), [5, 10, 15, 20, 30, 60]
        )
        self.assertEqual(autosave_interval_choices(1)[0], 5)
        self.assertEqual(autosave_interval_choices(9999)[-1], 3600)

    def test_apply_mapping_does_not_create_unknown_fields(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            config = AppConfig(config_path=Path(temp_dir) / "config.ini")
            config.apply_mapping({"unknown_setting": 123, "autosave_interval": 30})
            self.assertFalse(hasattr(config, "unknown_setting"))
            self.assertEqual(config.autosave_interval, 30)


if __name__ == "__main__":
    unittest.main()
