"""Translations for the local web interface; spreadsheet data stays unchanged."""
import re

RU = {
    "Spreadsheet tools for education": "Инструменты для работы с отчётностью",
    "Compare school records, group statistics and export Excel reports on your own computer.": "Сравнивайте таблицы, формируйте сводную статистику и выгружайте отчёты Excel на своём компьютере.",
    "Try sample data": "Попробовать на примере",
    "Four fictional schools in two staffing snapshots. No names or personal information.": "Две таблицы со ставками четырёх условных школ. Персональных данных нет.",
    "Before.xlsx": "До изменений (.xlsx)",
    "After.xlsx": "После изменений (.xlsx)",
    "Run sample comparison": "Сравнить пример",
    "Compare workbooks": "Сверка таблиц",
    "Detect added, removed and modified records using a unique identifier.": "Найдите добавленные, удалённые и изменённые строки по уникальному идентификатору.",
    "Before workbook (.xlsx)": "Исходная таблица (.xlsx)",
    "After workbook (.xlsx)": "Новая таблица (.xlsx)",
    "Before worksheet (optional)": "Исходный лист (необязательно)",
    "After worksheet (optional)": "Новый лист (необязательно)",
    "First worksheet": "Первый лист",
    "Unique key column": "Столбец с уникальным идентификатором",
    "Enter the exact header from both workbooks.": "Введите точное название столбца из обеих таблиц.",
    "Preview comparison": "Посмотреть сверку",
    "Export report": "Скачать отчёт",
    "Group statistics": "Сводная статистика",
    "Count records by district or another category and optionally sum a numeric field.": "Посчитайте записи по районам или другим категориям, при необходимости просуммируйте числовой столбец.",
    "Workbook (.xlsx)": "Таблица (.xlsx)",
    "Worksheet (optional)": "Лист (необязательно)",
    "Group column": "Столбец для группировки",
    "Numeric column (optional)": "Числовой столбец (необязательно)",
    "Leave empty to count rows only.": "Оставьте пустым, чтобы только посчитать строки.",
    "Preview statistics": "Посмотреть статистику",
    "Preview opens in another tab; return to this tab to export without reselecting files.": "Результат откроется в новой вкладке. Вернитесь сюда, чтобы скачать отчёт без повторного выбора файлов.",
    "Use a header row and up to 10,000 rows, 60 columns and 8 MB per workbook. Column names are case-sensitive. Formula cells use Excel's cached values.": "Первая строка — заголовки. До 10 000 строк, 60 столбцов и 8 МБ на файл. Регистр букв в названиях важен. Формулы читаются по сохранённым значениям Excel.",
    "Local processing, no cloud services": "Локальная обработка, без облачных сервисов",
    "Back to tools": "К инструментам",
    "Comparison results": "Результаты сверки",
    "Unchanged": "Без изменений",
    "Changed": "Изменено",
    "Added": "Добавлено",
    "Removed": "Удалено",
    "Before only": "Только в исходной таблице",
    "After only": "Только в новой таблице",
    "Only shared columns were compared.": "Сравнивались только общие столбцы.",
    "Changed cells": "Изменённые ячейки",
    "Key": "Идентификатор",
    "Column": "Столбец",
    "Before": "Было",
    "After": "Стало",
    "Record status": "Статус записей",
    "Status": "Статус",
    "Return to the original tab and choose Export report to save the complete workbook.": "Вернитесь в исходную вкладку и нажмите «Скачать отчёт», чтобы сохранить полный результат.",
    "Grouped statistics": "Сводная статистика",
    "Grand total": "Всего",
    "Groups": "Группы",
    "Rows": "Строки",
    "Numeric values": "Числовые значения",
    "Sum: {metric}": "Сумма: {metric}",
    "(blank)": "(пусто)",
    "Showing {limit} of {total} rows. Export for the complete result.": "Показано {limit} из {total} строк. Скачайте отчёт для полного результата.",
    "No rows to display.": "Нет записей для отображения.",
    "Check your input": "Проверьте введённые данные",
    "Select an XLSX workbook.": "Выберите файл XLSX.",
    "Choose an XLSX file no larger than 8 MB.": "Выберите файл XLSX размером не более 8 МБ.",
    "Workbook expands beyond the safety limit.": "Размер распакованной таблицы превышает допустимый предел.",
    "Encrypted workbooks are not supported.": "Зашифрованные таблицы не поддерживаются.",
    "Could not read the XLSX workbook.": "Не удалось прочитать файл XLSX.",
    "Worksheet exceeds 10,000 data rows or 60 columns.": "Лист превышает предел в 10 000 строк или 60 столбцов.",
    "The first row must contain unique, nonempty text column names.": "В первой строке должны быть уникальные непустые текстовые заголовки.",
    "Worksheet exceeds the row or column limit.": "Превышено допустимое число строк или столбцов.",
    "Found data in a column without a header.": "Обнаружены данные в столбце без заголовка.",
    "All comparison keys must be nonempty.": "Все идентификаторы для сверки должны быть непустыми.",
    "Invalid request length.": "Некорректный размер запроса.",
    "Request is empty or too large.": "Запрос пуст или слишком велик.",
    "Invalid form encoding.": "Некорректный формат формы.",
    "Invalid or repeated form field.": "Некорректное или повторяющееся поле формы.",
    "Invalid form token. Reload the page.": "Недействительный токен формы. Обновите страницу.",
    "Not found": "Страница не найдена",
}


def language(value):
    return value if value in ("en", "ru") else "en"


def translate(locale, message, **values):
    template = RU.get(message, message) if locale == "ru" else message
    return template.format(**values) if values else template


def translate_error(locale, message):
    if locale != "ru":
        return message
    for pattern, replacement in (
        (r"^Worksheet not found: (.*)$", r"Лист не найден: \1"),
        (r"^Missing columns: (.*)$", r"Не найдены столбцы: \1"),
        (r"^Duplicate key: (.*)\. Choose a unique identifier\.$", r"Повторяющийся идентификатор: \1. Выберите уникальный столбец."),
        (r"^Column '(.*)' must contain numbers or blank cells\.$", r"Столбец «\1» должен содержать числа или пустые ячейки."),
    ):
        if re.match(pattern, message, re.DOTALL):
            return re.sub(pattern, replacement, message, flags=re.DOTALL)
    return RU.get(message, message)
