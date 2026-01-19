# veo3-prompt-generator

Скрипт читает сценарий из `.docx`, извлекает абзацы (и секции типа Introduction/Chapter), генерирует по одному видео‑промпту на абзац через LLM и сохраняет результат в `output.csv`.

## Запуск

1. Установите зависимости:

```bash
pip install -r requirements.txt
```

2. Создайте `.env` (или задайте переменные окружения вручную).

3. Запустите:

```bash
python main.py
```

## Переменные окружения

### YandexGPTLite (по умолчанию)

```bash
LLM_PROVIDER=yandex
YANDEX_FOLDER_ID=your_folder_id
YANDEX_API_KEY=your_api_key
```

### OpenAI

```bash
LLM_PROVIDER=openai
OPENAI_API_KEY=your_openai_api_key
```

## Примеры запуска

```bash
LLM_PROVIDER=yandex python main.py
```

```bash
LLM_PROVIDER=openai python main.py
```

## Файлы

- `input_file.docx` — входной сценарий
- `prompt.txt` — system prompt
- `output.csv` — результат
