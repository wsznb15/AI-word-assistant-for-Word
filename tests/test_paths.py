"""Tests for writable-path fallback used by the packaged executable."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import main
from paper_assistant.config import AppConfig
from paper_assistant.paths import is_dir_writable, user_data_dir


class PathsTests(unittest.TestCase):
    def test_user_data_dir_is_per_user_location(self) -> None:
        self.assertEqual(user_data_dir().name, "论文实时写作助手")

    def test_is_dir_writable_on_new_directory(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            self.assertTrue(is_dir_writable(Path(temp_dir) / "new-data"))


class SelectConfigTests(unittest.TestCase):
    def test_writable_app_dir_keeps_local_config(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            app_dir = Path(temp_dir)
            AppConfig(config_path=app_dir / "config.ini", autosave_interval=61).save()
            config, config_path = main._select_config(app_dir)
            self.assertEqual(config_path, app_dir / "config.ini")
            self.assertEqual(config.autosave_interval, 61)

    def test_readonly_app_dir_moves_existing_settings_to_user_dir(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            app_dir = root / "app"
            fallback = root / "user-data"
            app_dir.mkdir()
            AppConfig(config_path=app_dir / "config.ini", autosave_interval=77).save()
            with patch.object(main, "is_dir_writable", return_value=False), patch.object(
                main, "user_data_dir", return_value=fallback
            ):
                config, config_path = main._select_config(app_dir)
            self.assertEqual(config_path, fallback / "config.ini")
            self.assertTrue((fallback / "config.ini").exists())
            self.assertEqual(config.data_dir, "data")
            self.assertEqual(config.autosave_interval, 77)
            self.assertTrue(any("程序目录不可写" in issue for issue in config.issues))

    def test_readonly_app_dir_without_config_creates_user_config(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            app_dir = root / "app"
            fallback = root / "user-data"
            app_dir.mkdir()
            with patch.object(main, "is_dir_writable", return_value=False), patch.object(
                main, "user_data_dir", return_value=fallback
            ):
                config, config_path = main._select_config(app_dir)
            self.assertEqual(config_path, fallback / "config.ini")
            self.assertTrue(config_path.exists())
            self.assertEqual(config.resolved_data_dir, fallback / "data")


if __name__ == "__main__":
    unittest.main()
