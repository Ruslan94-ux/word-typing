import ctypes
import random
import sys
import unittest
from types import SimpleNamespace
from unittest.mock import Mock, call, patch

import word_typing


class ComError(Exception):
    hresult = -1


class WordTypingTests(unittest.TestCase):
    def setUp(self):
        self.word = Mock(Visible=True)
        self.word.Documents.Count = 1
        self.window = self.word.ActiveWindow
        self.window.Hwnd = 100
        self.window.Document.ReadOnly = False
        self.window.Document.TrackRevisions = False
        self.cursor = self.window.Selection.Range
        self.connect = Mock(return_value=self.word)
        modules = {
            "pywintypes": SimpleNamespace(com_error=ComError),
            "win32com.client": SimpleNamespace(GetActiveObject=self.connect),
        }
        self.enterContext(patch.dict("sys.modules", modules))
        self.enterContext(patch("sys.platform", "win32"))
        self.enterContext(patch("builtins.print"))
        self.sleep = self.enterContext(patch("word_typing.time.sleep"))
        self.sleep.side_effect = KeyboardInterrupt

    def keyboard_mode(self):
        self.enterContext(patch.object(sys, "argv", ["word_typing.py", "--keyboard"]))
        self.enterContext(patch("word_typing.TYPO_CHANCE", 0))
        self.cursor.Start = self.cursor.End = 7
        api = Mock()
        self.enterContext(patch.object(ctypes, "WinDLL", return_value=api, create=True))

        def thread_info(thread, pointer):
            self.assertEqual(thread, 0)
            info = pointer._obj
            self.assertEqual(info.cbSize, 72 if ctypes.sizeof(ctypes.c_void_p) == 8 else 48)
            info.hwndActive = 100
            info.hwndFocus = 101
            return 1

        def class_name(handle, buffer, size):
            self.assertEqual(handle, 101)
            buffer.value = "_WwG"
            return len(buffer.value)

        api.GetGUIThreadInfo.side_effect = thread_info
        api.GetClassNameW.side_effect = class_name
        api.GetAsyncKeyState.return_value = 0
        api.GetForegroundWindow.return_value = 100
        api.SendInput.return_value = 2
        return api

    def test_keyboard_sends_unicode_key_down_and_up(self):
        api = self.keyboard_mode()
        with patch("word_typing.paragraph", return_value="Я"):
            self.assertEqual(word_typing.main(), 0)
        api.SendInput.assert_called_once()
        count, events, size = api.SendInput.call_args.args
        self.assertEqual(count, 2)
        self.assertEqual(size, 40 if ctypes.sizeof(ctypes.c_void_p) == 8 else 28)
        offset = 8 if size == 40 else 4
        for event, flags in zip(events, (0x04, 0x06)):
            data = bytes(event)
            self.assertEqual(int.from_bytes(data[:4], "little"), 1)
            self.assertEqual(data[offset:offset + 4], bytes(2) + "Я".encode("utf-16-le"))
            self.assertEqual(int.from_bytes(data[offset + 4:offset + 8], "little"), flags)
        self.cursor.InsertAfter.assert_not_called()

    def test_keyboard_waits_for_word_then_stops_on_alt_tab(self):
        api = self.keyboard_mode()
        api.GetForegroundWindow.return_value = 200

        def switch_windows(_):
            api.GetForegroundWindow.return_value = 200 if api.SendInput.called else 100
            if self.sleep.call_count > 2:
                self.fail("Набор продолжился после смены окна")

        self.sleep.side_effect = switch_windows
        with patch("word_typing.paragraph", return_value="Я."):
            self.assertEqual(word_typing.main(), 0)
        api.SendInput.assert_called_once()
        self.cursor.InsertAfter.assert_not_called()

    def test_keyboard_stops_if_word_never_gains_focus(self):
        api = self.keyboard_mode()
        api.GetForegroundWindow.return_value = 999
        self.sleep.side_effect = [None] * 61 + [KeyboardInterrupt]
        self.assertEqual(word_typing.main(), 1)
        api.SendInput.assert_not_called()
        self.cursor.InsertAfter.assert_not_called()

    def test_keyboard_stops_on_selection(self):
        api = self.keyboard_mode()
        self.cursor.End = 11
        self.assertEqual(word_typing.main(), 1)
        api.SendInput.assert_not_called()
        self.cursor.InsertAfter.assert_not_called()

    def test_keyboard_rechecks_focus_immediately_before_send(self):
        api = self.keyboard_mode()

        def open_find_box(char, document):
            def find_box(handle, buffer, size):
                buffer.value = "Edit"
                return 4

            api.GetClassNameW.side_effect = find_box
            return char

        with patch("word_typing.typed_key", side_effect=open_find_box):
            self.assertEqual(word_typing.main(), 0)
        api.SendInput.assert_not_called()
        self.cursor.InsertAfter.assert_not_called()

    def test_keyboard_stops_before_typo_if_focus_has_changed(self):
        api = self.keyboard_mode()

        def leave_word(char, document):
            api.GetForegroundWindow.return_value = 200
            return "ы"

        with patch("word_typing.paragraph", return_value="ф"), patch(
            "word_typing.typed_key", side_effect=leave_word
        ):
            self.assertEqual(word_typing.main(), 0)
        api.SendInput.assert_not_called()
        self.cursor.InsertAfter.assert_not_called()

    def test_keyboard_stops_on_another_document(self):
        api = self.keyboard_mode()
        self.sleep.side_effect = [None, KeyboardInterrupt]

        def switch_document(*args):
            self.word.ActiveWindow = Mock(Hwnd=200)
            return 2

        api.SendInput.side_effect = switch_document
        self.assertEqual(word_typing.main(), 0)
        api.SendInput.assert_called_once()
        self.cursor.InsertAfter.assert_not_called()

    def test_keyboard_stops_if_modifier_is_down(self):
        api = self.keyboard_mode()
        api.GetAsyncKeyState.side_effect = lambda vk: -32768 if vk == 0x11 else 0
        self.sleep.side_effect = [None] * 61 + [KeyboardInterrupt]
        self.assertEqual(word_typing.main(), 1)
        api.SendInput.assert_not_called()
        self.cursor.InsertAfter.assert_not_called()

    def test_keyboard_never_issues_enter_or_backspace(self):
        api = self.keyboard_mode()
        self.sleep.side_effect = [None, None, None, KeyboardInterrupt]
        self.cursor.Text = "ы"
        with patch("word_typing.paragraph", return_value="ф\rЯ"), patch(
            "word_typing.typed_key", side_effect=["ы", "\r", "Я"]
        ):
            self.assertEqual(word_typing.main(), 0)
        self.assertEqual(self.cursor.InsertAfter.call_args_list, [call("ы"), call("\r")])
        self.assertEqual(self.cursor.Text, "ф")
        api.SendInput.assert_called_once()

    def test_keyboard_fails_on_blocked_or_partial_input(self):
        api = self.keyboard_mode()
        for sent in (0, 1):
            with self.subTest(sent=sent):
                api.SendInput.return_value = sent
                self.assertEqual(word_typing.main(), 1)
        self.cursor.InsertAfter.assert_not_called()

    def test_word_not_running(self):
        self.connect.side_effect = ComError
        self.assertEqual(word_typing.main(), 1)
        self.connect.assert_called_once_with("Word.Application")
        self.assertEqual(self.word.mock_calls, [])

    def test_no_open_document(self):
        self.word.Documents.Count = 0
        self.assertEqual(word_typing.main(), 1)
        self.cursor.InsertAfter.assert_not_called()

    def test_hidden_word(self):
        self.word.Visible = False
        self.assertEqual(word_typing.main(), 1)
        self.cursor.InsertAfter.assert_not_called()

    def test_read_only_document(self):
        self.window.Document.ReadOnly = True
        self.assertEqual(word_typing.main(), 1)
        self.cursor.InsertAfter.assert_not_called()

    def test_typing_after_selection_until_ctrl_c(self):
        self.sleep.side_effect = [None, None, KeyboardInterrupt]
        with patch("word_typing.paragraph", return_value="Я.\r"):
            self.assertEqual(word_typing.main(), 0)
        expected = [call.Collapse(0)]
        for char in "Я.\r":
            expected.extend([call.InsertAfter(char), call.Collapse(0), call.Select()])
        self.assertEqual(self.cursor.mock_calls, expected)
        delays = [args[0] for args, _ in self.sleep.call_args_list]
        self.assertLess(delays[0], min(delays[1:]))

    def test_speed_includes_thinking_and_corrections(self):
        self.sleep.side_effect = None
        with patch("word_typing.random", random.Random(165)):
            texts = [word_typing.paragraph() for _ in range(20)]
            with patch("word_typing.paragraph", side_effect=[*texts, KeyboardInterrupt]):
                self.assertEqual(word_typing.main(), 0)
        delays = [args[0] for args, _ in self.sleep.call_args_list]
        speed = 60 * sum(map(len, texts)) / sum(delays)
        self.assertTrue(180 <= speed <= 250, speed)
        self.assertTrue(any(1.5 <= delay <= 3.5 for delay in delays))

    def test_ctrl_c_during_typo_corrects_the_inserted_letter(self):
        self.cursor.Text = "ы"
        with patch("word_typing.paragraph", return_value="ф"), patch(
            "word_typing.random.random", return_value=0
        ):
            self.assertEqual(word_typing.main(), 0)
        self.cursor.InsertAfter.assert_called_once_with("ы")
        self.assertEqual(self.cursor.Text, "ф")

    def test_correction_preserves_user_edit(self):
        def edit_text(_):
            self.cursor.Text = "правка"
            raise KeyboardInterrupt

        self.sleep.side_effect = edit_text
        with patch("word_typing.paragraph", return_value="ф"), patch(
            "word_typing.random.random", return_value=0
        ):
            self.assertEqual(word_typing.main(), 0)
        self.cursor.InsertAfter.assert_called_once_with("ы")
        self.assertEqual(self.cursor.Text, "правка")

    def test_no_intentional_typos_when_tracking_changes(self):
        self.window.Document.TrackRevisions = True
        with patch("word_typing.paragraph", return_value="ф"), patch(
            "word_typing.random.random", return_value=0
        ):
            self.assertEqual(word_typing.main(), 0)
        self.cursor.InsertAfter.assert_called_once_with("ф")

    def test_switching_documents_stops_typing(self):
        other_window = Mock(Hwnd=200)

        def switch_window(_):
            self.sleep.assert_called_once()
            self.word.ActiveWindow = other_window

        self.sleep.side_effect = switch_window
        self.assertEqual(word_typing.main(), 0)
        self.cursor.InsertAfter.assert_called_once()
        other_window.Selection.Range.InsertAfter.assert_not_called()

    def test_word_closes_during_typing(self):
        self.cursor.InsertAfter.side_effect = ComError
        self.assertEqual(word_typing.main(), 1)
        self.cursor.InsertAfter.assert_called_once()
        self.connect.assert_called_once()

    def test_paragraph_has_three_sentences_and_a_paragraph_break(self):
        text = word_typing.paragraph()
        self.assertTrue(text.endswith(".\r"))
        self.assertEqual(text.count("."), 3)
        self.assertRegex(text, "[А-Я]")


if __name__ == "__main__":
    unittest.main()
