import random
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
