"""Итоговый проект: постепенно заполните многоточия. Исходные таблицы не изменяйте."""
from pathlib import Path
from collections import Counter
from openpyxl import load_workbook, Workbook

def read_price(path):
    book = load_workbook(path, data_only=True, read_only=True)
    try:
        rows = iter(book.active.values)
        if tuple(next(rows)) != ("Артикул", "Наименование", "Цена, коп."):
            raise ValueError("Неверные заголовки")
        result = []
        for code, name, price in rows:
            if not isinstance(code, str) or not code.strip():
                raise ValueError("Артикул должен быть непустой строкой")
            if type(price) is not int or price < 0:
                raise ValueError("Цена должна быть целым числом копеек")
            # Шаг 31: добавьте тройку (очищенный артикул, название, цена).
            result.append(...)
        return result
    finally:
        book.close()

def duplicates(rows):
    counts = Counter(code for code, _, _ in rows)
    repeated = []
    for code, count in counts.items():
        # Шаг 32: выберите артикулы, встречающиеся больше одного раза.
        if ...:
            repeated.append(code)
    return sorted(repeated)

def price_index(rows):
    repeated = set(duplicates(rows))
    result = {}
    for code, _, price in rows:
        # Шаг 33: оставьте только артикулы без повторов.
        if ...:
            result[code] = price
    return result

def compare(old_rows, new_rows):
    errors = set(duplicates(old_rows)) | set(duplicates(new_rows))
    old, new = price_index(old_rows), price_index(new_rows)
    changes = []
    for code in sorted((set(old) | set(new)) - errors):
        a, b = old.get(code), new.get(code)
        # Шаг 34: допишите условия и разницу. None означает несуществующую цену.
        if ...:
            status, delta = "NEW", None
        elif ...:
            status, delta = "REMOVED", None
        elif ...:
            status, delta = "CHANGED", ...
        else:
            status, delta = "SAME", 0
        changes.append((code, a, b, status, delta))
    return changes, sorted(errors)

def summarize(changes, errors):
    counts = {"NEW": 0, "REMOVED": 0, "CHANGED": 0, "SAME": 0}
    for _, _, _, status, _ in changes:
        counts[status] += ...  # Шаг 35: увеличьте счётчик
    counts["DUPLICATE"] = ...
    return counts

def export_report(path, changes, errors):
    path = Path(path)
    if path.exists():
        raise FileExistsError("Выберите новое имя отчёта")
    book = Workbook()
    sheet = book.active
    sheet.title = "Сверка"
    sheet.append(["Артикул", "Старая цена, коп.", "Новая цена, коп.", "Статус", "Изменение, коп."])
    for row in changes:
        sheet.append(...)  # Шаг 36: добавьте строку сверки
        sheet.cell(sheet.max_row, 1).number_format = "@"
    exceptions = book.create_sheet("Исключения")
    exceptions.append(["Артикул", "Причина"])
    for code in errors:
        exceptions.append(...)  # Артикул и причина
        exceptions.cell(exceptions.max_row, 1).number_format = "@"
    summary = book.create_sheet("Итоги")
    summary.append(["Статус", "Количество"])
    for key, value in summarize(changes, errors).items():
        summary.append(...)  # Статус и количество
    book.save(path)
    book.close()
