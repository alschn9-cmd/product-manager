import os
from dotenv import load_dotenv

# Загружаем .env один раз
load_dotenv(override=True)  # принудительно перезаписать переменные окружения, игнорируя битые значения

OPENAI_API_KEY = os.getenv("OPENAI_API_KEY")
ASSISTANT_ID = os.getenv("ASSISTANT_ID")
TELEGRAM_TOKEN = os.getenv("TELEGRAM_TOKEN")
# Ассистенты для пайплайна документа (имена в .env могут отличаться по регистру)
CATALOG_ASSISTANT_ID = os.getenv("CATALOG_ASSISTANT_ID") or os.getenv("Catalogue_assistant_ID")
SITE_ASSISTANT_ID = os.getenv("SITE_ASSISTANT_ID") or os.getenv("Site_ASSISTANT_ID")

# Диагностика (временно)
print("SRC MODULE FILE:", __file__)
print("cwd:", os.getcwd())
print("env has OPENAI_API_KEY:", bool(OPENAI_API_KEY))
print("env has ASSISTANT_ID:", bool(ASSISTANT_ID))
print("env has TELEGRAM_TOKEN:", bool(TELEGRAM_TOKEN), "len=", 0 if not TELEGRAM_TOKEN else len(TELEGRAM_TOKEN))