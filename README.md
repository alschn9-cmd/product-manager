# Product Manager

Telegram-бот для обработки даташитов: извлечение текста (OCR), формирование карточки каталога и сайта, запись в Google Sheets и ответы на вопросы по загруженным продуктам (RAG).

**Репозиторий:** https://github.com/alschn9-cmd/product-manager

---

## Возможности

### Технологическая роль (файл)

Отправьте в бот **PDF** или **DOCX**:

1. Извлечение текста (встроенный текст PDF или OCR для сканов)
2. Очистка текста (`ingest/clean.py`)
3. Генерация данных каталога (OpenAI Assistant)
4. Генерация карточки для сайта (OpenAI Assistant)
5. Слияние, переименование по правилам ITK
6. Индексация в **ChromaDB** (чанки + embeddings) для поиска
7. Запись строки в **Google Sheets**
8. Отправка готовой карточки в Telegram

### Пользовательская роль (текст)

Текстовый вопрос по уже загруженным даташитам:

- поиск релевантных фрагментов в Chroma (`products`)
- ответ через **gpt-4o-mini** (RAG)
- кеш ответов в SQLite (`rag_cache.db`)

---

## Стек

| Компонент | Назначение |
|-----------|------------|
| Python 3.12+ | Основной язык |
| python-telegram-bot | Telegram API |
| OpenAI API | Assistants (каталог/сайт), embeddings, RAG |
| Tesseract + Poppler | OCR сканов PDF |
| ChromaDB | Векторное хранилище даташитов |
| gspread | Google Sheets |
| SQLite | Кеш RAG-ответов |

---

## Структура проекта

```
Product manager_2/
├── main_open_ai_ocr.py   # Точка входа, Telegram-бот
├── src.py                # Загрузка переменных из .env
├── ingest/
│   └── clean.py          # Очистка текста после OCR
├── pipeline/
│   ├── indexing.py       # Индексация в Chroma (техн. роль)
│   └── answer_question.py # RAG-ответы (пользов. роль)
├── vector_store.py       # ChromaDB, chunking, поиск
├── rag_pipeline.py       # RAG: кеш → поиск → LLM
├── cache.py              # SQLite-кеш вопросов
├── evaluate_ragas.py     # Офлайн-оценка RAG (опционально)
├── requirements.txt
├── chroma_db/            # Данные Chroma (не в git)
└── .env                  # Секреты (не в git)
```

---

## Требования

### Системное (Windows)

- **Python 3.12+**
- **Tesseract OCR** — https://github.com/UB-Mannheim/tesseract/wiki  
  Языки: `rus`, `eng`
- **Poppler** (для `pdf2image`) — https://github.com/oschwartz10612/poppler-windows/releases  

Пути к Tesseract и Poppler задаются в `main_open_ai_ocr.py`:

```python
POPPLER_PATH = r"C:\...\poppler\Library\bin"
TESSERACT_CMD = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
```

### API и ключи

- Telegram Bot Token — [@BotFather](https://t.me/BotFather)
- OpenAI API Key
- Два Assistant ID: каталог и сайт
- Google Service Account JSON — доступ к таблице Sheets

---

## Установка

```powershell
cd "C:\Users\User\Documents\Обучение\АИ\Product manager_2"
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
```

> Используйте `python -m pip`, если команда `pip` выдаёт ошибку про старый путь к другому venv.

---

## Настройка `.env`

Создайте файл `.env` в корне проекта:

```env
TELEGRAM_TOKEN=your_telegram_bot_token
OPENAI_API_KEY=sk-...

CATALOG_ASSISTANT_ID=asst_...
SITE_ASSISTANT_ID=asst_...
```

Опционально:

```env
GOOGLE_SERVICE_ACCOUNT_FILE=service_account.json
```

Файл **`service_account.json`** положите в корень проекта и выдайте сервисному аккаунту доступ к Google-таблице (редактор).  
ID таблицы и имя листа — в `main_open_ai_ocr.py` (`GOOGLE_SHEET_ID`, `GOOGLE_SHEET_NAME`).

---

## Запуск

```powershell
.\.venv\Scripts\Activate.ps1
python main_open_ai_ocr.py
```

В консоли: `Бот запущен!` — затем пишите боту в Telegram.

### Команды в Telegram

| Действие | Результат |
|----------|-----------|
| `/start` | Краткая справка по двум ролям |
| PDF / DOCX | Технологический пайплайн |
| Текстовый вопрос | RAG по проиндексированным даташитам |

---

## ChromaDB и чанки

- Коллекция: **`products`**
- Каталог на диске: **`./chroma_db`**
- Разбиение: ~500 символов, overlap 100 (`vector_store.py`)

Просмотр чанков (пример):

```powershell
python -c "from vector_store import VectorStore; vs=VectorStore('products','./chroma_db'); d=vs.collection.get(include=['documents','metadatas']); print(len(d['ids']), 'chunks')"
```

После загрузки PDF в статусе бота отображается число проиндексированных фрагментов.

---

## Что не попадает в Git

См. `.gitignore`: `.env`, `service_account.json`, `.venv/`, `chroma_db/`, `rag_cache.db`, архивы.

---

## Обновление кода на GitHub

```powershell
git add .
git commit -m "Описание изменений"
git push
```

---

## Лицензия

Уточните у владельца репозитория. По умолчанию — частный учебный/рабочий проект.
