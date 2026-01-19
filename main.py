from docx import Document
import csv
import os
from yandexgptlite import YandexGPTLite
from dotenv import load_dotenv, find_dotenv
from pathlib import Path
from docx.opc.exceptions import PackageNotFoundError
import requests
import sys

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
LIMIT = 12

# Температура для LLM
TEMPERATURE = 0.7

# Получение LLM модели
LLM_PROVIDER = os.getenv("LLM_PROVIDER", "yandex").lower()
ACTIVE_PROVIDER = LLM_PROVIDER
YANDEX_LLM = None

OPENAI_API_URL = "https://api.openai.com/v1/chat/completions"
OPENAI_MODEL = os.getenv("OPENAI_MODEL", "gpt-3.5-turbo")


def validate_provider_envs() -> None:
    """
    Проверяем обязательные переменные окружения для выбранного провайдера.
    """
    if LLM_PROVIDER == "yandex":
        required = ["YANDEX_FOLDER_ID", "YANDEX_API_KEY"]
    elif LLM_PROVIDER == "openai":
        required = ["OPENAI_API_KEY"]
    else:
        raise RuntimeError(
            "Неподдерживаемый LLM_PROVIDER. Используйте 'yandex' или 'openai'."
        )

    missing = [name for name in required if not os.getenv(name)]
    if missing:
        joined = ", ".join(missing)
        raise RuntimeError(
            f"Отсутствуют необходимые переменные среды для '{LLM_PROVIDER}': {joined}"
        )


def build_yandex_llm() -> YandexGPTLite:
    folder_id = os.getenv("YANDEX_FOLDER_ID")
    api_key = os.getenv("YANDEX_API_KEY")
    return YandexGPTLite(folder=folder_id, token=api_key)


def init_llm_provider() -> None:
    """
    Инициализируем провайдера один раз при старте.
    """
    global ACTIVE_PROVIDER, YANDEX_LLM
    validate_provider_envs()
    ACTIVE_PROVIDER = LLM_PROVIDER
    if ACTIVE_PROVIDER == "yandex":
        YANDEX_LLM = build_yandex_llm()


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
    """
    prompt = PROMPT_FILE.read_text(encoding="utf-8")

    # Секция полезна как контекст, но если её нет — просто не добавляем
    section_line = f"\n\nSection: {section}" if section else ""
    system_prompt = f"{prompt}{section_line}\nReturn ONLY the final prompt in English."

    if ACTIVE_PROVIDER == "yandex":
        if YANDEX_LLM is None:
            raise RuntimeError("Yandex LLM не инициализирован.")
        raw = YANDEX_LLM.create_completion(
            paragraph_text,
            temperature=temperature,
            system_prompt=system_prompt,
        )
        return raw.strip()

    if ACTIVE_PROVIDER == "openai":
        api_key = os.getenv("OPENAI_API_KEY")
        headers = {
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json",
        }
        payload = {
            "model": OPENAI_MODEL,
            "temperature": temperature,
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": paragraph_text},
            ],
        }
        resp = requests.post(OPENAI_API_URL, headers=headers, json=payload, timeout=60)
        if resp.status_code != 200:
            raise RuntimeError(f"OpenAI API error: {resp.status_code} {resp.text}")
        data = resp.json()
        content = data["choices"][0]["message"]["content"]
        return content.strip()

    raise RuntimeError("Unsupported LLM_PROVIDER. Use 'yandex' or 'openai'.")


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

    try:
        init_llm_provider()
    except RuntimeError as exc:
        print(f"Error: {exc}")
        sys.exit(1)

    raw_items = extract_items_with_sections(str(DOCX_PATH))  # [(section, n, text), ...]

    # берём первые LIMIT
    raw_items = raw_items[:LIMIT] if LIMIT > 0 else raw_items

    items_for_csv = []
    for section, n, text in raw_items:
        prompt = generate_video_prompt(section, text, temperature=TEMPERATURE)
        items_for_csv.append((section, n, text, prompt))

    save_to_csv(items_for_csv, str(OUT_CSV))
    print("Saved:", OUT_CSV)
