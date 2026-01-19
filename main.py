from docx import Document
import csv
import os
from yandexgptlite import YandexGPTLite
from dotenv import load_dotenv, find_dotenv
from pathlib import Path
from docx.opc.exceptions import PackageNotFoundError

# Подгружаем переменные окружения
load_dotenv(find_dotenv())

# Получаем путь до директории
BASE_DIR = Path(__file__).resolve().parent

# Прописываем путь до файла с промптом
PROMPT_FILE = BASE_DIR / "prompt.txt"

# Входной файл сценария (docx)
DOCX_PATH = BASE_DIR / "input_file.docx"

# Выходной CSV
OUT_CSV = BASE_DIR / "output.csv"

# Для теста можно прогонять только первые N пунктов
LIMIT = 2

# Температура для LLM
TEMPERATURE = 0.7
# LLM = YandexGPTLite(folder=os.getenv("YANDEX_FOLDER_ID"), token=os.getenv("YANDEX_API_KEY"))


def build_llm() -> YandexGPTLite | None:
    """
    Создаём LLM-клиент, если в окружении есть ключи.
    Если ключей нет — вернём None, чтобы скрипт не падал при тесте парсинга.
    """
    folder_id = os.getenv("YANDEX_FOLDER_ID")
    api_key = os.getenv("YANDEX_API_KEY")

    if not folder_id or not api_key:
        return None

    return YandexGPTLite(folder=folder_id, token=api_key)


def is_list_item(paragraph) -> bool:
    """
     Проверка является ли абзац пунктом списка. Срабатывает только
     если в документе использована "настоящая" нумерация
    """
    return bool(paragraph._p.xpath("./w:pPr/w:numPr"))


def get_heading(text: str) -> str | None:
    """
    Ищем заголовки секций.
    ('Introduction' и 'Chapter ...')
    """
    t = text.strip()
    low = t.lower()
    if low == "introduction" or low.startswith("chapter"):
        return t
    return None


def extract_items_with_sections(docx_path: str) -> list[tuple[str, int, str]]:
    """
    Возвращает список пунктов: (section, index, paragraph_text)

    Логика:
    1) Если встретили заголовок (Introduction / Chapter ...) – запоминаем текущую секцию
    2) Если в документе есть Word-нумерация (список) – режем по ней
    """
    try:
        doc = Document(docx_path)
    except PackageNotFoundError as e:
        raise ValueError(f"File is not a valid .docx: {docx_path}") from e

    items = []  # (section, n, text)

    current_section = None       # текущая секция (Introduction/Chapter...)
    cur_parts = []               # куски текста текущего пункта
    cur_num = 0                  # индекс текущего пункта
    cur_section_for_item = None  # нашли ли хоть один пункт Word-нумерации

    for p in doc.paragraphs:
        text = (p.text or "").strip()
        if not text:
            continue

        # 1) если это заголовок — обновляем текущую секцию
        heading = get_heading(text)
        if heading:
            current_section = heading
            continue

        # 2) начало нового нумерованного пункта
        if is_list_item(p):
            # сохранить предыдущий
            if cur_parts:
                items.append((cur_section_for_item, cur_num, " ".join(cur_parts).strip()))
                cur_parts = []

            cur_num += 1
            cur_section_for_item = current_section  # фиксируем секцию для этого пункта
            cur_parts.append(text)
        else:
            # продолжение текущего пункта
            if cur_num > 0:
                cur_parts.append(text)

    # фиксируем последний пункт
    if cur_parts:
        items.append((cur_section_for_item, cur_num, " ".join(cur_parts).strip()))

    return items


def generate_video_prompt(section: str, paragraph_text: str, temperature: float = 0.7) -> str:
    """
    Просим LLM сгенерировать 1 prompt на английском.
    Если LLM не настроен (нет ключей) — вернём заглушку, чтобы пайплайн не падал.
    """
    prompt = PROMPT_FILE.read_text(encoding="utf-8")

    # Секция полезна как контекст, но если её нет — просто не добавляем
    section_line = f"\n\nSection: {section}" if section else ""
    system_prompt = f"{prompt}{section_line}\nReturn ONLY the final prompt in English."

    llm = build_llm()

    if llm is None:
        return "[LLM_NOT_CONFIGURED]"

    raw = llm.create_completion(paragraph_text, temperature=temperature, system_prompt=system_prompt)

    return raw.strip()


def save_to_csv(items: list, output_path: str):
    """
    В CSV сохраняем столбцы: section, index, video_prompt
    """
    with open(output_path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["section", "index", "video_prompt"])
        for section, idx, text, prompt in items:
            w.writerow([section, idx, prompt])
    # (В CSV можно добавить и сам текст сценария, прописав w.writerow([section, idx, text, prompt]))


if __name__ == "__main__":

    raw_items = extract_items_with_sections(str(DOCX_PATH))  # [(section, n, text), ...]

    # берём первые LIMIT
    raw_items = raw_items[:LIMIT] if LIMIT > 0 else raw_items

    items_for_csv = []
    for section, n, text in raw_items:
        prompt = generate_video_prompt(section, text, temperature=TEMPERATURE)
        items_for_csv.append((section, n, text, prompt))

    save_to_csv(items_for_csv, str(OUT_CSV))
    print("Saved:", OUT_CSV)
