import platform
import threading
import time

import pyautogui
import pyperclip


_clipboard_lock = threading.Lock()


def send_unicode_text(text: str):
    if not text:
        return
    with _clipboard_lock:
        # If reading fails, do not replace clipboard content that cannot be saved.
        original = pyperclip.paste()
        modifier = "command" if platform.system() == "Darwin" else "ctrl"
        try:
            pyperclip.copy(text)
            try:
                pyautogui.keyDown(modifier)
                pyautogui.press("v")
                # The target application may read the clipboard asynchronously.
                time.sleep(0.15)
            finally:
                pyautogui.keyUp(modifier)
        finally:
            pyperclip.copy(original)
