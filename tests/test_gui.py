"""GUI interaction regressions with in-memory storage and no Office/network access."""

from __future__ import annotations

import logging
from pathlib import Path
import tkinter as tk
import unittest
from unittest.mock import MagicMock, patch

from paper_assistant.ai import AIResult
from paper_assistant.config import AppConfig
from paper_assistant.crypto import LocalCipher
from paper_assistant.docx_watch import DocxWatchState, STATUS_OK
from paper_assistant.gui import AIContext, PaperAssistantApp
from paper_assistant.storage import LoadedDocument
from paper_assistant.ui_theme import COLORS
from paper_assistant.word_sync import STATUS_LOCKED, STATUS_WAITING_DOCUMENT, WordSyncState
from paper_assistant.versions import VersionRecord


class WorkspaceGuiTests(unittest.TestCase):
    def setUp(self) -> None:
        try:
            self.root = tk.Tk()
        except tk.TclError as exc:
            self.skipTest(f"Tk display unavailable: {exc}")
        self.root.withdraw()
        self.addCleanup(self._destroy_root)
        self.callback_errors: list[str] = []
        self.root.report_callback_exception = lambda _t, exc, _tb: self.callback_errors.append(str(exc))
        self.config = AppConfig(
            config_path=Path("gui-test-config.ini"),
            word_sync_enabled=False, clipboard_enabled=False, save_docx=False,
        )
        storage = MagicMock()
        storage.load_current.return_value = LoadedDocument()
        storage.load_word_sync_recovery.return_value = None
        storage.load_file_watch_recovery.return_value = None
        storage.data_dir = Path("gui-test-data")
        versions = MagicMock()
        versions.latest.return_value = None
        versions.list_versions.return_value = []
        versions.count = 0
        self.storage = storage
        for name, value in (("StorageManager", storage), ("VersionManager", versions)):
            stub = patch(f"paper_assistant.gui.{name}", return_value=value)
            stub.start()
            self.addCleanup(stub.stop)
        for name in ("_start_clipboard_monitor", "_start_word_sync_monitor",
                     "_start_docx_watch_monitor", "_show_startup_notices"):
            stub = patch.object(PaperAssistantApp, name)
            stub.start()
            self.addCleanup(stub.stop)
        self.app = PaperAssistantApp(self.root, self.config, LocalCipher(False), logging.getLogger("gui-test"))
        self.root.geometry("1440x900")
        self.root.deiconify()
        self.settle()

    def _destroy_root(self) -> None:
        try:
            if hasattr(self, "app"):
                self.app._closing = True
            for after_id in self.root.tk.splitlist(self.root.tk.call("after", "info")):
                self.root.after_cancel(after_id)
            self.root.destroy()
        except tk.TclError:
            pass

    def settle(self) -> None:
        # Let geometry/Configure callbacks run in Tk's own event loop, not sleeps.
        self.root.after(130, self.root.quit)
        self.root.mainloop()
        self.root.update_idletasks()
        self.assertEqual(self.callback_errors, [])

    def test_empty_output_and_save_status_are_unambiguous(self) -> None:
        self.assertEqual(self.app._get_ai_output(), "")
        self.assertIn("尚未保存", self.app.save_state_var.get())
        self.assertIn("disabled", self.app.ai_copy_button.state())
        self.app.dirty = True
        self.app._update_save_state()
        self.assertIn("助手稿：有未保存修改", self.app.save_state_var.get())
        self.app.dirty = False
        self.app.last_saved_at = "2026-12-06 09:42:00"
        self.app._update_save_state()
        self.assertIn("助手稿：已保存", self.app.save_state_var.get())

    def test_selection_survives_ai_controls_focus_and_request_uses_selection(self) -> None:
        self.app._set_editor_text("摘要\n待润色的正文片段。\n无需发送的另一段。")
        self.app.editor.tag_add("sel", "2.0", "2.end")
        expected = self.app.editor.get("2.0", "2.end")
        self.app.extra_entry.focus_set()
        self.settle()
        self.assertEqual(self.app.editor.get("sel.first", "sel.last"), expected)
        result = AIResult(text="修订后的段落。", action="学术润色", provider="openai_compatible",
                          model="offline-test", elapsed_seconds=.1, input_chars=len(expected), output_chars=8)
        self.app.ai_client = MagicMock()
        self.app.ai_client.process.return_value = result
        with patch("paper_assistant.gui.threading.Thread") as thread:
            self.app._run_ai()
            thread.call_args.kwargs["target"]()
        self.app._poll_queues()
        self.assertEqual(self.app.ai_client.process.call_args.args[1], expected)
        self.assertEqual(self.app._get_ai_output(), result.text)
        self.assertNotIn("disabled", self.app.ai_replace_button.state())

    def test_apply_replace_uses_assistant_editor_and_keeps_other_text(self) -> None:
        self.app._set_editor_text("原段落\n保留的段落")
        self.app.ai_context = AIContext("1.0", "1.end", "原段落", "其他")
        self.app._set_ai_output("新段落")
        with patch.object(self.app, "_save_now", return_value=True) as save:
            self.app._apply_ai_replace()
        self.assertEqual(self.app._get_editor_text(), "新段落\n保留的段落")
        self.assertEqual(save.call_args.kwargs["source"], "ai")
        self.assertIn("disabled", self.app.ai_replace_button.state())

    def test_settings_close_preserves_variables_and_widgets(self) -> None:
        self.app._open_settings()
        self.settle()
        original = self.app.set_model_var
        self.app.set_model_var.set("offline-test")
        self.app.settings_window.withdraw()
        self.app._open_settings()
        self.settle()
        self.assertIs(self.app.set_model_var, original)
        self.assertEqual(self.app.set_model_var.get(), "offline-test")
        self.assertTrue(self.app.word_button.winfo_exists())
        self.assertEqual(len(self.app.notebook.tabs()), 2)

    def test_compact_workspace_switches_without_losing_text(self) -> None:
        self.app._set_editor_text("窄窗口仍保留的正文")
        self.root.geometry("900x650")
        self.settle()
        # Window managers may deliver Configure asynchronously; evaluate the
        # layout against the current width deterministically.
        self.app._apply_workspace_layout()
        self.settle()
        self.assertTrue(self.app._compact_layout)
        self.app._show_workspace_page("assistant")
        self.settle()
        self.assertTrue(int(self.app.workspace.panecget(self.app.editor_panel, "hide")))
        self.assertFalse(int(self.app.workspace.panecget(self.app.assistant_panel, "hide")))
        self.assertEqual(self.app.word_note_label.winfo_manager(), "")
        self.assertGreater(self.app.ai_output.winfo_height(), 35)
        self.assertTrue(self.app.ai_canvas.winfo_manager())
        # The AI column scrolls instead of collapsing the result area.
        bounds = self.app.ai_canvas.bbox("all")
        self.assertIsNotNone(bounds)
        self.assertGreaterEqual(bounds[3], self.app.ai_canvas.winfo_height())
        self.app._show_workspace_page("editor")
        self.settle()
        self.assertEqual(self.app._get_editor_text(), "窄窗口仍保留的正文")
        self.root.geometry("1440x900")
        self.settle()
        self.app._apply_workspace_layout()
        self.settle()
        self.assertFalse(self.app._compact_layout)
        self.assertFalse(int(self.app.workspace.panecget(self.app.assistant_panel, "hide")))

    def test_file_status_does_not_claim_wps_unsaved_content_is_read(self) -> None:
        self.config.doc_watch_enabled = True
        self.config.doc_watch_path = "C:/Papers/论文.docx"
        self.app._update_docx_watch_display(DocxWatchState(
            code=STATUS_OK, message="文件读取正常", path=self.config.doc_watch_path, last_mtime=1))
        self.assertIn("论文.docx", self.app.source_name_var.get())
        self.assertIn("不包含 WPS 未保存内容", self.app.source_hint_var.get())
        self.assertIn("轮询", self.app.docx_watch_status_var.get())
        self.app.last_saved_at = "2026-12-06 09:42:00"
        self.app._update_save_state()
        self.assertIn("助手稿", self.app.save_state_var.get())

    def test_clear_result_restores_separate_placeholder(self) -> None:
        self.app._set_ai_output("示例结果")
        self.app._set_ai_action_buttons(True)
        self.app._clear_ai_output()
        self.settle()
        self.assertEqual(self.app._get_ai_output(), "")
        self.assertTrue(self.app.ai_empty_hint.winfo_manager())
        self.assertIn("disabled", self.app.ai_copy_button.state())

    def test_word_strip_exposes_sync_read_and_lock_on_main_screen(self) -> None:
        self.settle()
        self.assertTrue(self.app.word_sync_check.winfo_ismapped())
        self.assertTrue(self.app.word_read_button.winfo_ismapped())
        self.assertTrue(self.app.word_lock_button.winfo_ismapped())
        self.assertEqual(str(self.app.word_sync_check.cget("variable")), str(self.app.word_sync_enabled_var))
        self.assertEqual(self.app.word_lock_button.cget("text"), "重新锁定 Word")

    def test_word_read_button_dispatches_read(self) -> None:
        with patch.object(self.app, "_read_word_document") as read:
            self.app.word_read_button.invoke()
        read.assert_called_once()

    def test_word_lock_button_dispatches_lock_wrapper(self) -> None:
        with patch.object(self.app, "_lock_current_word_document") as lock:
            self.app.word_lock_button.invoke()
        lock.assert_called_once()

    def test_lock_current_word_enables_sync_then_relocks(self) -> None:
        self.config.word_sync_enabled = False
        self.app.word_sync_enabled_var.set(False)
        with patch.object(self.app, "_on_word_sync_toggle") as toggle, patch.object(
            self.app, "_relock_word_document"
        ) as relock:
            self.app._lock_current_word_document()
        self.assertTrue(self.app.word_sync_enabled_var.get())
        toggle.assert_called_once()
        relock.assert_called_once()

    def test_lock_current_word_when_enabled_only_relocks(self) -> None:
        self.config.word_sync_enabled = True
        with patch.object(self.app, "_on_word_sync_toggle") as toggle, patch.object(
            self.app, "_relock_word_document"
        ) as relock:
            self.app._lock_current_word_document()
        toggle.assert_not_called()
        relock.assert_called_once()

    def test_word_strip_status_and_colors_follow_lock_state(self) -> None:
        self.config.word_sync_enabled = True
        self.app._update_word_sync_display(
            WordSyncState(code=STATUS_LOCKED, message="已锁定", document_name="论文.docx")
        )
        self.assertEqual(self.app.word_sync_status_var.get(), "已锁定 · 论文.docx")
        self.assertEqual(self.app.word_status_dot.cget("foreground"), COLORS["success"])
        self.assertEqual(self.app.word_sync_status_label.cget("foreground"), COLORS["success"])
        self.app._update_word_sync_display(
            WordSyncState(code=STATUS_WAITING_DOCUMENT, message="等待文档")
        )
        self.assertEqual(self.app.word_sync_status_var.get(), "等待 Word 文档")
        self.assertEqual(self.app.word_status_dot.cget("foreground"), COLORS["warning"])

    def test_current_version_marker_is_visible_in_tree(self) -> None:
        record = VersionRecord(
            version_id="v_test", created_at="2026-12-06 09:42:00",
            timestamp=1.0, source="manual", note="答辩前",
            char_count=12, sha256="x", document_name="论文.docx",
        )
        other = VersionRecord(
            version_id="v_other", created_at="2026-12-06 09:30:00",
            timestamp=0.5, source="autosave", note="自动保存",
            char_count=10, sha256="y",
        )
        self.app.versions.list_versions.return_value = [record, other]
        self.app.versions.get_version.return_value = MagicMock(text="", record=record)
        self.app.current_version_id = "v_test"
        self.app._refresh_versions()
        self.settle()
        shown = self.app.version_tree["displaycolumns"]
        self.assertIn("state", shown)
        self.assertEqual(self.app.version_tree.set("v_test", "state"), "当前")
        self.assertEqual(self.app.version_tree.set("v_other", "state"), "")


if __name__ == "__main__":
    unittest.main()
