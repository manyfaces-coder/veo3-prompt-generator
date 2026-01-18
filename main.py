from docx import Document

def is_list_item(paragraph) -> bool:
    """
     Проверка является ли абзац пунктом списка. Срабатывает только
     если в документе использована "настоящая" нумерация
    """
    # print(paragraph._p.xpath("./w:pPr/w:numPr"))
    return bool(paragraph._p.xpath("./w:pPr/w:numPr"))

def is_heading_text(text: str) -> bool:
    low = text.strip().lower()
    return low == "introduction" or low.startswith("chapter")


def get_heading(text: str) -> str | None:
    t = text.strip().lower()
    if t == "introduction":
        return t
    if t.startswith("chapter"):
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


if __name__ == "__main__":

    DOCX_PATH = "input_file.docx"

    LIMIT = 5


    raw_items = extract_items_with_sections(DOCX_PATH)  # [(section, n, text), ...]
    print("Raw items:", raw_items[:LIMIT])

