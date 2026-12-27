"""Системный ввод печатных символов в активное окно Word."""

import ctypes
from ctypes import POINTER, Structure, Union, byref, c_int, c_uint16, c_uint32, c_void_p, sizeof


class _KeyboardInput(Structure):
    _fields_ = [
        ("wVk", c_uint16), ("wScan", c_uint16), ("dwFlags", c_uint32),
        ("time", c_uint32), ("dwExtraInfo", c_void_p),
    ]


class _MouseInput(Structure):
    # Windows проверяет размер всего INPUT, включая самый большой вариант объединения.
    _fields_ = [
        ("dx", c_int), ("dy", c_int), ("mouseData", c_uint32),
        ("dwFlags", c_uint32), ("time", c_uint32), ("dwExtraInfo", c_void_p),
    ]


class _Payload(Union):
    _fields_ = [("ki", _KeyboardInput), ("mi", _MouseInput)]


class _Input(Structure):
    _fields_ = [("type", c_uint32), ("data", _Payload)]


class _GuiThreadInfo(Structure):
    _fields_ = [
        ("cbSize", c_uint32), ("flags", c_uint32),
        ("hwndActive", c_void_p), ("hwndFocus", c_void_p),
        ("hwndCapture", c_void_p), ("hwndMenuOwner", c_void_p),
        ("hwndMoveSize", c_void_p), ("hwndCaret", c_void_p),
        ("rcCaret", c_int * 4),
    ]


INPUT_KEYBOARD = 1
KEYEVENTF_KEYUP = 0x02
KEYEVENTF_UNICODE = 0x04
# Левая и правая кнопки мыши, Shift, Ctrl, Alt, обе клавиши Windows.
HELD_KEYS = (0x01, 0x02, 0x10, 0x11, 0x12, 0x5B, 0x5C)


class WordKeyboard:
    def __init__(self) -> None:
        api = ctypes.WinDLL("user32")
        api.GetGUIThreadInfo.argtypes = (c_uint32, POINTER(_GuiThreadInfo))
        api.GetGUIThreadInfo.restype = c_int
        api.GetClassNameW.argtypes = (c_void_p, ctypes.c_wchar_p, c_int)
        api.GetClassNameW.restype = c_int
        api.GetAsyncKeyState.argtypes = (c_int,)
        api.GetAsyncKeyState.restype = ctypes.c_short
        api.GetForegroundWindow.argtypes = ()
        api.GetForegroundWindow.restype = c_void_p
        api.SendInput.argtypes = (c_uint32, POINTER(_Input), c_int)
        api.SendInput.restype = c_uint32
        self.api = api

    def ready(self, handle: int) -> bool:
        info = _GuiThreadInfo(cbSize=sizeof(_GuiThreadInfo))
        if not self.api.GetGUIThreadInfo(0, byref(info)):
            return False
        if info.hwndActive != handle or not info.hwndFocus or info.hwndMenuOwner:
            return False
        # Исключаем поиск, ленту и диалоги внутри того же окна Word.
        name = ctypes.create_unicode_buffer(64)
        if not self.api.GetClassNameW(info.hwndFocus, name, len(name)) or name.value != "_WwG":
            return False
        if any(self.api.GetAsyncKeyState(key) & 0x8000 for key in HELD_KEYS):
            return False
        return self.api.GetForegroundWindow() == handle

    def send(self, handle: int, char: str) -> bool:
        if len(char) != 1 or not char.isprintable() or ord(char) > 0xFFFF:
            raise ValueError("Ожидается один печатный символ базовой плоскости Unicode.")
        events = (_Input * 2)()
        for event, flags in zip(events, (KEYEVENTF_UNICODE, KEYEVENTF_UNICODE | KEYEVENTF_KEYUP)):
            event.type = INPUT_KEYBOARD
            event.data.ki = _KeyboardInput(wScan=ord(char), dwFlags=flags)
        if not self.ready(handle):
            return False
        if self.api.SendInput(2, events, sizeof(_Input)) != 2:
            raise OSError("Windows не приняла пару событий клавиатуры.")
        return True
