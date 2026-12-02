import platform
import threading
import time

import pyautogui

_clipboard_lock = threading.Lock()


class MacClipboard:
    """Save every pasteboard item and its representations before injection."""
    def __init__(self):
        from AppKit import NSPasteboard, NSPasteboardItem, NSPasteboardTypeString
        from Foundation import NSData
        self.board = NSPasteboard.generalPasteboard()
        self.item_class = NSPasteboardItem
        self.string_type = NSPasteboardTypeString
        self.data_class = NSData

    def snapshot(self):
        change_count = self.board.changeCount()
        items = []
        for item in self.board.pasteboardItems() or []:
            values = []
            for kind in item.types():
                data = item.dataForType_(kind)
                if data is None:
                    raise RuntimeError("无法完整备份剪贴板")
                values.append((kind, bytes(data)))
            items.append(values)
        if self.board.changeCount() != change_count:
            raise RuntimeError("备份时剪贴板发生变化")
        return items

    def set_text(self, text):
        self.board.clearContents()
        if not self.board.setString_forType_(text, self.string_type):
            raise RuntimeError("无法写入剪贴板")
        return self.board.changeCount()

    def restore(self, items, change_count):
        if self.board.changeCount() != change_count:
            return  # Do not overwrite a clipboard change made by the user.
        restored = []
        for values in items:
            item = self.item_class.alloc().init()
            for kind, value in values:
                data = self.data_class.dataWithBytes_length_(value, len(value))
                if not item.setData_forType_(data, kind):
                    raise RuntimeError("无法恢复剪贴板格式")
            restored.append(item)
        self.board.clearContents()
        if restored and not self.board.writeObjects_(restored):
            raise RuntimeError("无法恢复剪贴板")


def send_unicode_text(text: str):
    if not text:
        return
    with _clipboard_lock:
        if platform.system() != "Darwin":
            raise RuntimeError("当前平台无法安全备份完整剪贴板")
        clipboard = MacClipboard()
        original = clipboard.snapshot()
        change_count = None
        try:
            try:
                change_count = clipboard.set_text(text)
            except Exception:
                clipboard.restore(original, clipboard.board.changeCount())
                raise
            try:
                pyautogui.keyDown("command")
                pyautogui.press("v")
                time.sleep(0.15)
            finally:
                pyautogui.keyUp("command")
        finally:
            if change_count is not None:
                clipboard.restore(original, change_count)
