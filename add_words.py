import argparse
import os
import openpyxl

EXCEL_PATH = "anki.xlsx"

def parse_args():
    parser = argparse.ArgumentParser(
        description="Массовое добавление новых слов из текстового файла в Excel-словарь."
    )
    parser.add_argument(
        "-i",
        "--input",
        type=str,
        required=True,
        help="Путь к текстовому файлу со словами (формат: fr\\teng\\trus)",
    )
    return parser.parse_args()


def load_existing_words(wb):
    """
    Загружает все существующие строки со всех листов Excel в множество (set)
    для мгновенной и точной проверки дубликатов.
    """
    existing_records = set()
    for sheet_name in wb.sheetnames:
        sheet = wb[sheet_name]
        for row in sheet.iter_rows(values_only=True):
            if not any(row):
                continue

            col_a = str(row[0]).strip() if len(row) > 0 and row[0] is not None else ""
            col_b = str(row[1]).strip() if len(row) > 1 and row[1] is not None else ""
            col_c = str(row[2]).strip() if len(row) > 2 and row[2] is not None else ""

            existing_records.add((col_a, col_b, col_c))
    return existing_records


def parse_line(line):
    """
    Разбирает строку по знаку табуляции.
    Возвращает кортеж (fr, en, ru). Если ru отсутствует, вернет empty string.
    """
    parts = [p.strip() for p in line.strip().split("\t")]
    
    # Фильтруем пустые строки или строки без минимального значения
    if not parts or not parts[0]:
        return None

    fr = parts[0]
    en = parts[1] if len(parts) > 1 else ""
    ru = parts[2] if len(parts) > 2 else ""

    return (fr, en, ru)


def main():
    args = parse_args()
    file_path = args.input

    if not os.path.exists(file_path):
        print(f"Ошибка: файл '{file_path}' не найден.")
        return

    if not os.path.exists(EXCEL_PATH):
        print(f"Ошибка: файл '{EXCEL_PATH}' не найден.")
        return

    wb = openpyxl.load_workbook(EXCEL_PATH)
    
    if "current" not in wb.sheetnames:
        print("Ошибка: лист 'current' не найден в anki.xlsx.")
        return

    sheet = wb["current"]
    existing_words = load_existing_words(wb)

    added_count = 0
    skipped_count = 0

    with open(file_path, "r", encoding="utf-8") as f:
        for line_num, line in enumerate(f, 1):
            parsed = parse_line(line)
            if not parsed:
                continue

            fr, en, ru = parsed

            # Точная проверка совпадения всей тройки слов
            if (fr, en, ru) in existing_words:
                skipped_count += 1
                continue

            # Добавляем новую запись
            sheet.append([fr, en, ru])
            existing_words.add((fr, en, ru))
            added_count += 1

    if added_count > 0:
        wb.save(EXCEL_PATH)

    print(f"Обработка завершена.")
    print(f"Добавлено новых слов: {added_count}")
    print(f"Пропущено дубликатов: {skipped_count}")


if __name__ == "__main__":
    main()