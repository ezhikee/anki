import csv
import os
import shutil
from pathlib import Path
import openpyxl
from google import genai
from PIL import Image

EXCEL_PATH = "data/anki_base.xlsx"
TARGET_SHEET = "current"
SCREENSHOTS_DIR = Path("screenshots")
PROCESSED_DIR = SCREENSHOTS_DIR / "processed"
CSV_OUTPUT_PATH = "import_to_anki.csv"
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp"}

PROMPT = """
Это скриншот упражнения из Duolingo (французский курс).
Извлеки изучаемую французскую фразу или слово и её английский перевод, игнорируя кнопки и шум интерфейса (Continue, Check, XP, имена персонажей, заголовки заданий).
Правила:
1. Если в предложении был пропуск, подставь правильный выбранный ответ, чтобы получилась целая грамотная фраза.
2. Исправь очевидные опечатки, если они есть.
3. Добавь точный, естественный перевод на русский язык.
4. Если на одном скриншоте несколько отдельных несвязанных слов (например, упражнение на подбор пар), выведи каждое с новой строки.

Верни ТОЛЬКО строки в формате:
fr\ten\tru
Без заголовков, маркдауна, кавычек и пояснений.
"""


def load_env(env_path=".env"):
    """Простая загрузка GEMINI_API_KEY из .env без лишних библиотек."""
    if not os.path.exists(env_path):
        return
    with open(env_path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if line and not line.startswith("#") and "=" in line:
                k, v = line.split("=", 1)
                os.environ.setdefault(k.strip(), v.strip().strip('"').strip("'"))


def load_existing_french(wb):
    """Собирает множество всех уже существующих французских фраз (в нижнем регистре)."""
    existing = set()
    for sheet_name in wb.sheetnames:
        sheet = wb[sheet_name]
        for row in sheet.iter_rows(values_only=True):
            if row and row[0]:
                existing.add(str(row[0]).strip().lower())
    return existing


def parse_response(text):
    """Разбирает ответ модели в список кортежей (fr, en, ru)."""
    results = []
    for raw_line in text.strip().splitlines():
        line = raw_line.strip()
        if not line or "\t" not in line:
            continue
        parts = [p.strip() for p in line.split("\t")]
        if len(parts) >= 2 and parts[0]:
            fr = parts[0]
            en = parts[1]
            ru = parts[2] if len(parts) > 2 else ""
            results.append((fr, en, ru))
    return results


def main():
    load_env()
    if not os.environ.get("GEMINI_API_KEY"):
        print("Ошибка: не задан GEMINI_API_KEY в .env или переменных окружения.")
        return

    SCREENSHOTS_DIR.mkdir(exist_ok=True)
    PROCESSED_DIR.mkdir(exist_ok=True)

    images = sorted(
        p for p in SCREENSHOTS_DIR.iterdir()
        if p.is_file() and p.suffix.lower() in IMAGE_EXTS
    )

    if not images:
        print(f"В папке '{SCREENSHOTS_DIR}' нет новых скриншотов.")
        return

    if not os.path.exists(EXCEL_PATH):
        print(f"Ошибка: база '{EXCEL_PATH}' не найдена.")
        return

    wb = openpyxl.load_workbook(EXCEL_PATH)
    if TARGET_SHEET not in wb.sheetnames:
        wb.create_sheet(TARGET_SHEET)
    sheet = wb[TARGET_SHEET]

    existing_fr = load_existing_french(wb)
    client = genai.Client()

    new_rows = []
    skipped_dups = 0

    for img_path in images:
        print(f"Обрабатываю: {img_path.name}...")
        try:
            with Image.open(img_path) as img:
                response = client.models.generate_content(
                    model="gemini-2.5-flash",
                    contents=[img, PROMPT],
                )
            parsed_items = parse_response(response.text)

            if not parsed_items:
                print(f"  [!] Не удалось распознать текст в {img_path.name}, оставляю в папке.")
                continue

            for fr, en, ru in parsed_items:
                if fr.lower() in existing_fr:
                    print(f"  [дубль] {fr}")
                    skipped_dups += 1
                    continue

                sheet.append([fr, en, ru])
                existing_fr.add(fr.lower())
                new_rows.append((fr, en, ru))
                print(f"  [+] {fr} | {en} | {ru}")

            shutil.move(str(img_path), PROCESSED_DIR / img_path.name)

        except Exception as e:
            print(f"  [ошибка] {img_path.name}: {e}")

    if new_rows:
        wb.save(EXCEL_PATH)
        with open(CSV_OUTPUT_PATH, "w", encoding="utf-8", newline="") as csvfile:
            writer = csv.writer(csvfile)
            writer.writerows(new_rows)
        print(f"\nГотово! Добавлено новых записей: {len(new_rows)}, пропущено дублей: {skipped_dups}.")
        print(f"Файл для импорта в Anki: {CSV_OUTPUT_PATH}")
    else:
        print(f"\nНовых слов не найдено (пропущено дублей: {skipped_dups}).")


if __name__ == "__main__":
    main()