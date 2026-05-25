import logging
import sys
import os

# Устанавливаем UTF-8 для всех операций
sys.stdout.reconfigure(encoding='utf-8')
os.environ['PYTHONUTF8'] = '1' 

from telegram import Update
from telegram.ext import ApplicationBuilder, MessageHandler, CommandHandler, filters, ContextTypes
from openai import OpenAI
from telegram.request import HTTPXRequest

from src import OPENAI_API_KEY, ASSISTANT_ID, TELEGRAM_TOKEN

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

user_threads = {}

client = OpenAI(api_key=OPENAI_API_KEY)

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "👋 Привет! Я бот-помощник.\n"
        "Отправь любое сообщение, и я передам его ассистенту OpenAI.")
    
async def handle_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_message = update.message.text
    user_id = update.message.from_user.id

    status_msg = await update.message.reply_text("Обрабатываю запрос...")

    try:
        # Работа с потоками. 
        if user_id in user_threads: # Проверяем, есть ли уже такой поток
            thread_id = user_threads[user_id] # Если есть, получаем его ID
        else:
            thread = client.beta.threads.create() # Если нет, создаем новый поток 
            thread_id = thread.id # Получаем ID от нового пользователя
            user_threads[user_id] = thread_id # Сохраняем его для конкретного пользователя

        # Отправляем сообщение пользователя в созданный поток 
        client.beta.threads.messages.create(
            thread_id=thread_id,
            role="user",
            content=user_message
        )
        # Запускаем ассистента для обработки потока    
        run = client.beta.threads.runs.create(
            thread_id=thread_id,
            assistant_id=ASSISTANT_ID
        )

        # Ожидаем завершения обработки
        while run.status in ("queued", "in_progress"):
            run = client.beta.threads.runs.retrieve(
                thread_id=thread_id,
                run_id=run.id
            )

        # Получаем список всех сообщений в потоке
        messages = client.beta.threads.messages.list(thread_id=thread_id)

        # Извлекаем ответы ассистента из сообщений потока
        response_texts = [
            msg.content[0].text.value
            for msg in reversed(messages.data)
            if msg.role == "assistant"
        ]
        # Собираем все ответы ассистента в одну строку 
        response = "\n".join(response_texts) if response_texts else "Нет ответа от ассистента."
        await status_msg.edit_text(response) # Обновляем статусное сообщение на ответ ассистента

    except Exception as e:
        logger.error(e) # Логируем ошибку
        await update.message.reply_text("Ошибка при обработке запроса. Попробуйте позже.")

# Запуск бота
def main():
    app = ApplicationBuilder().token(TELEGRAM_TOKEN).build() # Инициализируем приложение Telegram бота с токеном
    
    app.add_handler(CommandHandler("start", start)) # Добавляем обработчик команды /start

    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_message)) # Добавляем обработчик всех текстовых сообщений, кроме комманд

    print("✅ Бот запущен!") # Выводим сообщение о запуске бота в консоль
    app.run_polling() # Запускаем бесконечный цикл ожидания событий (polling)

if __name__ == "__main__": # Запускаем функцию main, если скрипт исполняется как основной
    main()