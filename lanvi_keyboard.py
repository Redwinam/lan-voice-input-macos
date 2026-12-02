import platform
import pyautogui

IS_WINDOWS = platform.system() == "Windows"

if IS_WINDOWS:
    import ctypes
    from ctypes import wintypes

    if not hasattr(wintypes, "ULONG_PTR"):
        wintypes.ULONG_PTR = ctypes.c_size_t

    user32 = ctypes.WinDLL("user32", use_last_error=True)

    INPUT_KEYBOARD = 1
    KEYEVENTF_KEYUP = 0x0002
    KEYEVENTF_UNICODE = 0x0004

    VK_BACK = 0x08
    VK_TAB = 0x09
    VK_RETURN = 0x0D
    VK_ESCAPE = 0x1B

    class MOUSEINPUT(ctypes.Structure):
        _fields_ = [
            ("dx", wintypes.LONG),
            ("dy", wintypes.LONG),
            ("mouseData", wintypes.DWORD),
            ("dwFlags", wintypes.DWORD),
            ("time", wintypes.DWORD),
            ("dwExtraInfo", wintypes.ULONG_PTR),
        ]

    class KEYBDINPUT(ctypes.Structure):
        _fields_ = [
            ("wVk", wintypes.WORD),
            ("wScan", wintypes.WORD),
            ("dwFlags", wintypes.DWORD),
            ("time", wintypes.DWORD),
            ("dwExtraInfo", wintypes.ULONG_PTR),
        ]

    class HARDWAREINPUT(ctypes.Structure):
        _fields_ = [
            ("uMsg", wintypes.DWORD),
            ("wParamL", wintypes.WORD),
            ("wParamH", wintypes.WORD),
        ]

    class _INPUTunion(ctypes.Union):
        _fields_ = [
            ("mi", MOUSEINPUT),
            ("ki", KEYBDINPUT),
            ("hi", HARDWAREINPUT),
        ]

    class INPUT(ctypes.Structure):
        _anonymous_ = ("union",)
        _fields_ = [("type", wintypes.DWORD), ("union", _INPUTunion)]

    def _send_input(inputs):
        n = len(inputs)
        arr = (INPUT * n)(*inputs)
        cb = ctypes.sizeof(INPUT)
        sent = user32.SendInput(n, arr, cb)
        if sent != n:
            err = ctypes.get_last_error()
            raise ctypes.WinError(err)

    def send_unicode_text(text: str):
        inputs = []
        for ch in text:
            code = ord(ch)
            inputs.append(INPUT(
                type=INPUT_KEYBOARD,
                ki=KEYBDINPUT(wVk=0, wScan=code, dwFlags=KEYEVENTF_UNICODE, time=0, dwExtraInfo=0)
            ))
            inputs.append(INPUT(
                type=INPUT_KEYBOARD,
                ki=KEYBDINPUT(wVk=0, wScan=code, dwFlags=KEYEVENTF_UNICODE | KEYEVENTF_KEYUP, time=0, dwExtraInfo=0)
            ))
        _send_input(inputs)

    def press_vk(vk_code: int, times: int = 1):
        for _ in range(times):
            down = INPUT(type=INPUT_KEYBOARD, ki=KEYBDINPUT(wVk=vk_code, wScan=0, dwFlags=0, time=0, dwExtraInfo=0))
            up = INPUT(type=INPUT_KEYBOARD, ki=KEYBDINPUT(wVk=vk_code, wScan=0, dwFlags=KEYEVENTF_KEYUP, time=0, dwExtraInfo=0))
            _send_input([down, up])

    def backspace(n: int):
        if n > 0:
            press_vk(VK_BACK, times=n)

    def press_enter():
        press_vk(VK_RETURN, times=1)

    def press_tab():
        press_vk(VK_TAB, times=1)

    def press_esc():
        press_vk(VK_ESCAPE, times=1)

else:
    from lanvi_clipboard import send_unicode_text

    def backspace(n: int):
        if n > 0:
            pyautogui.press("backspace", presses=n)

    def press_enter():
        pyautogui.press("enter")

    def press_tab():
        pyautogui.press("tab")

    def press_esc():
        pyautogui.press("esc")

