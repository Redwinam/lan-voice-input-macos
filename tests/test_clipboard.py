import threading
import unittest
from unittest.mock import Mock, patch

import lanvi_clipboard as module


class ClipboardTests(unittest.TestCase):
    def test_preserves_items_and_empty_clipboard(self):
        for original in ([[("public.rtf", b"rich"), ("public.png", b"image")]], []):
            with self.subTest(original=original):
                board = Mock()
                board.changeCount.return_value = 7
                item_class, data_class = Mock(), Mock()
                board.pasteboardItems.return_value = []
                clipboard = module.MacClipboard.__new__(module.MacClipboard)
                clipboard.board, clipboard.item_class = board, item_class
                clipboard.data_class = data_class
                if original:
                    item = Mock()
                    item.types.return_value = [kind for kind, _ in original[0]]
                    item.dataForType_.side_effect = lambda kind: dict(original[0])[kind]
                    board.pasteboardItems.return_value = [item]
                snapshot = clipboard.snapshot()
                self.assertEqual(snapshot, original)
                clipboard.restore(snapshot, 7)
                board.clearContents.assert_called_once()
                self.assertEqual(board.writeObjects_.called, bool(original))
                if original:
                    self.assertEqual(item_class.alloc.return_value.init.return_value.setData_forType_.call_count, 2)

    def test_concurrent_injections_restore_original(self):
        state = {"value": [[("image", b"original")]], "count": 0}
        first_paste = threading.Event()
        release = threading.Event()
        class Clipboard:
            def snapshot(self):
                return state["value"]
            def set_text(self, text):
                state["value"] = text
                state["count"] += 1
                return state["count"]
            def restore(self, original, count):
                if state["count"] == count:
                    state["value"] = original
        def pause(_):
            if not first_paste.is_set():
                first_paste.set()
                self.assertTrue(release.wait(2))
        with patch.object(module, "MacClipboard", Clipboard), \
             patch.object(module.platform, "system", return_value="Darwin"), \
             patch.object(module, "pyautogui"), patch.object(module.time, "sleep", side_effect=pause):
            first = threading.Thread(target=module.send_unicode_text, args=("first",))
            second = threading.Thread(target=module.send_unicode_text, args=("second",))
            first.start()
            self.assertTrue(first_paste.wait(2))
            second.start()
            release.set()
            first.join(2)
            second.join(2)
            self.assertFalse(first.is_alive() or second.is_alive())
        self.assertEqual(state["value"], [[("image", b"original")]])

    def test_failure_restores_and_external_change_is_not_overwritten(self):
        clipboard = Mock()
        clipboard.snapshot.return_value = [[("image", b"original")]]
        clipboard.set_text.return_value = 42
        with patch.object(module, "MacClipboard", return_value=clipboard), \
             patch.object(module.platform, "system", return_value="Darwin"), \
             patch.object(module.pyautogui, "press", side_effect=RuntimeError("failed")), \
             patch.object(module.pyautogui, "keyDown"), patch.object(module.pyautogui, "keyUp"):
            with self.assertRaises(RuntimeError):
                module.send_unicode_text("text")
        clipboard.restore.assert_called_once_with(clipboard.snapshot.return_value, 42)
        native = module.MacClipboard.__new__(module.MacClipboard)
        native.board = Mock()
        native.board.changeCount.return_value = 43
        native.restore([], 42)
        native.board.clearContents.assert_not_called()

    def test_failed_snapshot_does_not_change_clipboard(self):
        clipboard = Mock()
        clipboard.snapshot.side_effect = RuntimeError("unavailable")
        with patch.object(module, "MacClipboard", return_value=clipboard), \
             patch.object(module.platform, "system", return_value="Darwin"):
            with self.assertRaises(RuntimeError):
                module.send_unicode_text("text")
        clipboard.set_text.assert_not_called()
