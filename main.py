from docx import Document
import csv
import os
from yandexgptlite import YandexGPTLite
from dotenv import load_dotenv, find_dotenv
from pathlib import Path


# Подгружаем переменный окружения
load_dotenv(find_dotenv())

# Получаем путь до директории
BASE_DIR = Path(__file__).resolve().parent

# Прописываем путь до файла с промптом
PATH_PROMPT = BASE_DIR / "prompt.txt"
LLM = YandexGPTLite(folder=os.getenv("YANDEX_FOLDER_ID"), token=os.getenv("YANDEX_API_KEY"))


def is_list_item(paragraph) -> bool:
    """
     Проверка является ли абзац пунктом списка. Срабатывает только
     если в документе использована "настоящая" нумерация
    """
    return bool(paragraph._p.xpath("./w:pPr/w:numPr"))


def is_heading_text(text: str) -> bool:
    low = text.strip().lower()
    return low == "introduction" or low.startswith("chapter")


def get_heading(text: str) -> str | None:
    t = text.strip()
    low = t.lower()
    if low == "introduction" or low.startswith("chapter"):
        return t
    return None


def extract_items_with_sections(docx_path: str) -> list[tuple[str, int, str]]:
    doc = Document(docx_path)

    items = []  # (section, n, text)
    current_section = None

    cur_parts = []
    cur_num = 0
    cur_section_for_item = None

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
    prompt = PATH_PROMPT.read_text(encoding="utf-8")
    section_prompt = f"{prompt}\n\nSection: {section}\nReturn ONLY the final prompt in English."

    raw = LLM.create_completion(paragraph_text, temperature=temperature, system_prompt=section_prompt)

    return raw.strip()


def save_to_csv(items: list, output_path: str):
    with open(output_path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["section", "index", "video_prompt"])
        for section, idx, text, prompt in items:
            w.writerow([section, idx, prompt])


if __name__ == "__main__":

    DOCX_PATH = "input_file.docx"
    OUT_CSV = "output.csv"

    LIMIT = 3

    raw_items = extract_items_with_sections(DOCX_PATH)  # [(section, n, text), ...]

    # берём первые LIMIT
    raw_items = raw_items[:LIMIT]

    items_for_csv = []
    for section, n, text in raw_items:
        prompt = generate_video_prompt(section, text, temperature=0.7)
        items_for_csv.append((section, n, text, prompt))

    save_to_csv(items_for_csv, OUT_CSV)
    print("Saved:", OUT_CSV)
