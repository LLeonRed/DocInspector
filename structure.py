"""Conservative heading recognition and structural rules, separate from typography."""
import re
import unicodedata


def normalize_title(text):
    text = unicodedata.normalize('NFKC', text).casefold().replace('ё', 'е')
    text = re.sub(r'\s+', ' ', text).strip()
    # Treat explicit chapter numbering as optional; Word's automatic numbering
    # is not part of paragraph.text. Preserve other words and digits.
    text = re.sub(r'^(?:(?:глава|раздел|chapter|section)\s+)?\d+(?:\.\d+)*(?:[.)\-–—:]\s*|\s+)', '', text)
    return text.rstrip(' .:').strip()


COMMON_HEADINGS = frozenset(normalize_title(x) for x in (
    'Введение', 'Заключение', 'Содержание', 'Оглавление', 'Список литературы',
    'Список использованных источников', 'Список использованной литературы',
    'Библиографический список', 'Основная часть', 'Теоретическая часть',
    'Практическая часть', 'Цель работы', 'Задание', 'Ход работы',
    'Результаты', 'Результаты работы', 'Вывод', 'Выводы', 'Приложение',
    'Introduction', 'Conclusion', 'Contents', 'Table of contents', 'References',
    'Abstract', 'Results', 'Discussion', 'Methods', 'Bibliography',
))


def unique_titles(titles):
    seen = set()
    result = []
    for title in titles:
        key = normalize_title(title)
        if key and key not in seen:
            seen.add(key)
            result.append(title.strip())
    return result
