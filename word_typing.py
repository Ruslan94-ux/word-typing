"""Посимвольный набор случайного текста в открытом документе Word."""

import random
import sys
import time

WD_COLLAPSE_END = 0
TYPO_CHANCE = 0.015


def paragraph() -> str:
    places = ("У реки", "На окраине города", "За мостом", "В парке", "У старой мельницы")
    events = (
        "шумят высокие деревья",
        "слышны шаги прохожих",
        "поют птицы",
        "ветер кружит сухие листья",
        "по дорожке катится красный мяч",
        "мальчик запускает воздушного змея",
        "пахнет свежим хлебом",
        "художник рисует осенний пейзаж",
    )
    pairs = zip(random.sample(places, 3), random.sample(events, 3))
    return " ".join(f"{place} {event}." for place, event in pairs) + "\r"


def typed_key(char: str, document) -> str:
    if not char.islower() or random.random() >= TYPO_CHANCE or document.TrackRevisions:
        return char
    for row in ("йцукенгшщзхъ", "фывапролджэ", "ячсмитьбю"):
        if char in row:
            i = row.index(char)
            neighbors = row[max(0, i - 1):i + 2].replace(char, "")
            return random.choice(neighbors)
    return char


def type_in_word(word, keyboard=None) -> int:
    if not word.Visible or word.Documents.Count == 0:
        print("Открой документ в Word, поставь курсор и запусти программу ещё раз.")
        return 1

    window = word.ActiveWindow
    document = window.Document
    if document.ReadOnly:
        print("Документ открыт только для чтения. Открой документ для редактирования.")
        return 1

    handle = window.Hwnd

    def same_window() -> bool:
        return word.Visible and word.Documents.Count > 0 and word.ActiveWindow.Hwnd == handle

    if keyboard is not None:
        print("За 15 секунд переключись в исходный документ Word и отпусти клавиши.")
        for _ in range(60):
            if keyboard.ready(handle):
                break
            time.sleep(0.25)
        else:
            print("Нет фокуса в редакторе Word. Набор не начался.")
            return 1

        print("Идёт набор с клавиатуры. Для остановки переключись в другое окно.")
    else:
        # Фоновый режим привязан к исходному диапазону документа.
        cursor = window.Selection.Range
        cursor.Collapse(WD_COLLAPSE_END)
        print("Идёт набор в Word. Для остановки нажми Ctrl+C в этом окне.")

    spaces_until_pause = random.randint(8, 16)
    while True:
        interval = random.uniform(0.21, 0.25)
        for char in paragraph():
            if not same_window():
                print("Исходное окно Word закрыто или сменилось. Набор остановлен.")
                return 0
            if keyboard is not None:
                cursor = window.Selection.Range
                if cursor.Start != cursor.End:
                    print("В Word выделен текст. Набор остановлен.")
                    return 1

            key = typed_key(char, document)
            if keyboard is not None and key == char and char != "\r":
                if not keyboard.send(handle, char):
                    return 0
            else:
                # Переносы и исправления адресуем только Word, без Enter и Backspace.
                if keyboard is not None and not keyboard.ready(handle):
                    return 0
                cursor.InsertAfter(key)
                if key != char:
                    try:
                        time.sleep(random.uniform(0.35, 0.75))
                    finally:
                        # Исправляем только свою букву, в том числе при Ctrl+C.
                        if cursor.Text == key:
                            cursor.Text = char
                    if not same_window():
                        return 0
                if keyboard is not None and not keyboard.ready(handle):
                    return 0
                cursor.Collapse(WD_COLLAPSE_END)
                cursor.Select()
            if char == " ":
                spaces_until_pause -= 1
            if spaces_until_pause == 0:
                time.sleep(random.uniform(1.5, 3.5))
                spaces_until_pause = random.randint(8, 16)
            elif char in ".\r":
                time.sleep(random.uniform(0.45, 0.85))
            else:
                time.sleep(interval * random.uniform(0.65, 1.35))


def main() -> int:
    if sys.platform != "win32":
        print("Для запуска нужны Windows и настольный Microsoft Word.")
        return 1

    try:
        from pywintypes import com_error
        from win32com.client import GetActiveObject
    except ImportError:
        print("Установи pywin32 командой py -3 -m pip install pywin32")
        return 1

    try:
        word = GetActiveObject("Word.Application")
    except com_error:
        print("Не удалось подключиться к Word. Открой в нём документ и повтори запуск.")
        return 1

    try:
        if "--keyboard" in sys.argv[1:]:
            from word_keyboard import WordKeyboard

            return type_in_word(word, WordKeyboard())
        return type_in_word(word)
    except KeyboardInterrupt:
        print("\nНабор остановлен.")
        return 0
    except OSError as error:
        print(f"Набор остановлен. {error}")
        return 1
    except com_error as error:
        print(f"Набор остановлен. Word или документ недоступен (код {error.hresult}).")
        return 1


if __name__ == "__main__":
    sys.exit(main())
