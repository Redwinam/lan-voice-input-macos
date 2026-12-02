import importlib
import sys
import types
import unittest
from unittest.mock import Mock, patch


class ClipboardTests(unittest.TestCase):
    def test_restores_after_success_and_injection_failure(self):
        for failure in (None, RuntimeError("keyboard failed")):
            keyboard = Mock()
            keyboard.press.side_effect = failure
            clipboard = Mock()
            clipboard.paste.return_value = "原始敏感文本"
            with patch.dict(sys.modules, {"pyautogui": keyboard, "pyperclip": clipboard}):
                sys.modules.pop("lanvi_clipboard", None)
                module = importlib.import_module("lanvi_clipboard")
                with patch.object(module.time, "sleep"):
                    if failure:
                        with self.assertRaises(RuntimeError):
                            module.send_unicode_text("new")
                    else:
                        module.send_unicode_text("new")
            self.assertEqual(clipboard.copy.call_args_list[0].args, ("new",))
            self.assertEqual(clipboard.copy.call_args_list[-1].args, ("原始敏感文本",))
            keyboard.keyUp.assert_called_once()

    def test_failed_backup_does_not_overwrite_clipboard(self):
        keyboard, clipboard = Mock(), Mock()
        clipboard.paste.side_effect = RuntimeError("unavailable")
        with patch.dict(sys.modules, {"pyautogui": keyboard, "pyperclip": clipboard}):
            sys.modules.pop("lanvi_clipboard", None)
            module = importlib.import_module("lanvi_clipboard")
            with self.assertRaises(RuntimeError):
                module.send_unicode_text("new")
        clipboard.copy.assert_not_called()
