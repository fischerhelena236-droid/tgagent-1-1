import asyncio
import logging
import os
from typing import Optional
import io

import httpx
from dotenv import load_dotenv
from docx import Document as DocxDocument
from telegram import Update, constants, InlineKeyboardMarkup, InlineKeyboardButton, InputFile
from telegram.ext import (
    AIORateLimiter,
    ApplicationBuilder,
    CommandHandler,
    ContextTypes,
    MessageHandler,
    CallbackQueryHandler,
    filters,
)

LOGGER = logging.getLogger(__name__)


class LMStudioClient:
    """Мини-клиент для LM Studio, совместимого с OpenAI Whisper API."""

    def __init__(self, base_url: str, model: str, timeout: float = 120.0) -> None:
        self.base_url = base_url.rstrip("/")
        self.model = model
        self.timeout = timeout

    async def transcribe(
        self,
        data: bytes,
        filename: str,
        content_type: Optional[str],
        prompt: Optional[str] = None,
    ) -> str:
        url = f"{self.base_url}/v1/audio/transcriptions"
        files = {
            "file": (filename, data, content_type or "application/octet-stream"),
        }
        payload = {"model": self.model}
        if prompt:
            payload["prompt"] = prompt

        async with httpx.AsyncClient(timeout=self.timeout) as client:
            response = await client.post(url, data=payload, files=files)
        response.raise_for_status()

        body = response.json()
        text = body.get("text")
        if not text:
            raise ValueError("LM Studio не вернул поле 'text'")
        return text.strip()


class GroqClient:
    """Мини-клиент для GroqCloud, совместимого с OpenAI Whisper API."""

    def __init__(
        self, base_url: str, api_key: str, model: str, timeout: float = 120.0
    ) -> None:
        self.base_url = base_url.rstrip("/")
        self.api_key = api_key
        self.model = model
        self.timeout = timeout

    async def transcribe(
        self,
        data: bytes,
        filename: str,
        content_type: Optional[str],
        prompt: Optional[str] = None,
    ) -> str:
        url = f"{self.base_url}/audio/transcriptions"
        files = {
            "file": (filename, data, content_type or "application/octet-stream"),
        }
        payload: dict[str, str] = {"model": self.model}
        if prompt:
            payload["prompt"] = prompt

        headers = {"Authorization": f"Bearer {self.api_key}"}

        async with httpx.AsyncClient(timeout=self.timeout) as client:
            response = await client.post(url, headers=headers, data=payload, files=files)
        response.raise_for_status()

        body = response.json()
        text = body.get("text")
        if not text:
            raise ValueError("Groq не вернул поле 'text'")
        return text.strip()


class GroqChatClient:
    """Клиент Groq для генерации служебных записок и текстовых ответов."""

    def __init__(
        self, base_url: str, api_key: str, model: str, timeout: float = 60.0
    ) -> None:
        self.base_url = base_url.rstrip("/")
        self.api_key = api_key
        self.model = model
        self.timeout = timeout

    async def generate_memo(self, mode: str, documents: list[str]) -> str:
        """Сгенерировать служебную записку по двум документам.

        mode: "simple" или "complex".
        documents: два больших текстовых блока из DOCX.
        """

        url = f"{self.base_url}/chat/completions"
        mode_description = "краткую и простую" if mode == "simple" else "подробную и структурированную"

        system_prompt = (
            "Ты помощник-юрист. По двум исходным документам готовь служебную записку на русском языке. "
            "Сначала сформируй саму служебную записку, а затем отдельным разделом 'Предложения по редактированию' "
            "перечисли, какие улучшения и правки можно внести в текст (стиль, структура, уточнения)."
        )

        user_content = (
            f"Режим записки: {mode_description}.\n\n"
            "Исходный документ 1:\n"
            f"{documents[0]}\n\n"
            "Исходный документ 2:\n"
            f"{documents[1]}"
        )

        payload = {
            "model": self.model,
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_content},
            ],
        }

        headers = {
            "Authorization": f"Bearer {self.api_key}",
            "Content-Type": "application/json",
        }

        async with httpx.AsyncClient(timeout=self.timeout) as client:
            response = await client.post(url, headers=headers, json=payload)
        response.raise_for_status()

        body = response.json()
        choices = body.get("choices") or []
        if not choices:
            raise ValueError("Groq не вернул варианты ответа для служебной записки")

        content = choices[0]["message"]["content"]
        return content.strip()


def load_settings() -> tuple[str, dict[str, str]]:
    load_dotenv()

    bot_token = os.getenv("TELEGRAM_BOT_TOKEN")
    if not bot_token:
        raise RuntimeError("Не найден TELEGRAM_BOT_TOKEN. Добавьте его в .env или переменные окружения.")

    asr_backend = (os.getenv("ASR_BACKEND") or "").strip().lower()
    if not asr_backend:
        asr_backend = "groq" if os.getenv("GROQ_API_KEY") else "lmstudio"

    if asr_backend == "groq":
        api_key = os.getenv("GROQ_API_KEY")
        if not api_key:
            raise RuntimeError("Не найден GROQ_API_KEY. Добавьте его в .env или переменные окружения.")

        base_url = os.getenv("GROQ_BASE_URL", "https://api.groq.com/openai/v1").rstrip("/")
        model = os.getenv("GROQ_ASR_MODEL", "whisper-large-v3-turbo")
        return bot_token, {"provider": "groq", "base_url": base_url, "model": model, "api_key": api_key}

    if asr_backend == "lmstudio":
        base_url = os.getenv("LM_STUDIO_BASE_URL", "http://127.0.0.1:1234").rstrip("/")
        model = os.getenv("LM_STUDIO_MODEL", "whisper-large-v3")
        return bot_token, {"provider": "lmstudio", "base_url": base_url, "model": model}

    raise RuntimeError("Неверное значение ASR_BACKEND. Используйте 'lmstudio' или 'groq'.")


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await update.message.reply_text(
        "Привет! Отправьте мне голосовое сообщение или аудиофайл — я верну текстовую расшифровку."
    )


async def help_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await update.message.reply_text(
        "Просто пришлите голосовое сообщение или аудиофайл.\n"
        "Если ничего не происходит — проверьте настройки распознавания (LM Studio или GROQ_API_KEY)."
    )


def build_filename(prefix: str, extension: str) -> str:
    return f"{prefix}.{extension.strip('.')}"


def extract_docx_text(data: bytes) -> str:
    """Извлечь текст из DOCX файла."""

    file_like = io.BytesIO(data)
    document = DocxDocument(file_like)
    lines: list[str] = []
    for para in document.paragraphs:
        if para.text:
            lines.append(para.text)
    return "\n".join(lines).strip()


def get_memo_template_path(mode: str) -> str:
    """Получить путь к шаблону служебной записки из переменных окружения."""

    if mode == "simple":
        return os.getenv("SIMPLE_MEMO_TEMPLATE_PATH", "templates/simple_memo.docx")
    if mode == "complex":
        return os.getenv("COMPLEX_MEMO_TEMPLATE_PATH", "templates/complex_memo.docx")
    raise ValueError(f"Неизвестный режим шаблона: {mode}")


async def send_memo_template(message, mode: str) -> None:
    """Отправить заранее подготовленный шаблон служебной записки пользователю."""

    path = get_memo_template_path(mode)
    if not os.path.isfile(path):
        label = "простой" if mode == "simple" else "сложной"
        await message.reply_text(
            f"Шаблон {label} служебной записки не найден. Поместите DOCX-файл по пути: {path}"
        )
        return

    try:
        caption = "Шаблон простой служебной записки" if mode == "simple" else "Шаблон сложной служебной записки"
        doc = InputFile(path, filename=os.path.basename(path))
        await message.reply_document(document=doc, caption=caption)
    except Exception as exc:  # pylint: disable=broad-except
        LOGGER.exception("Не удалось отправить шаблон служебной записки: %s", exc)
        await message.reply_text("Ошибка при отправке файла шаблона. Попробуйте ещё раз позже.")


async def _start_memo(update: Update, context: ContextTypes.DEFAULT_TYPE, mode: str) -> None:
    message = update.effective_message
    if not message:
        return

    context.user_data["memo_mode"] = mode
    context.user_data["memo_docs"] = []
    label = "простая" if mode == "simple" else "сложная"
    await message.reply_text(
        f"Режим служебной записки: {label}.\n"
        "Отправьте два документа Word (.docx) подряд: сначала первый, затем второй."
    )


async def memo_simple(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await _start_memo(update, context, "simple")


async def memo_complex(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await _start_memo(update, context, "complex")


async def memo_menu(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Показать кнопки выбора типа служебной записки."""

    message = update.effective_message
    if not message:
        return

    keyboard = [
        [
            InlineKeyboardButton("Простая записка", callback_data="memo_simple"),
            InlineKeyboardButton("Сложная записка", callback_data="memo_complex"),
        ]
    ]
    reply_markup = InlineKeyboardMarkup(keyboard)

    await message.reply_text("Выберите тип служебной записки:", reply_markup=reply_markup)


async def memo_button_handler(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Обработчик нажатий на кнопки выбора типа служебной записки."""

    query = update.callback_query
    if not query:
        return

    await query.answer()
    data = query.data or ""

    if data == "memo_simple":
        await _start_memo(update, context, "simple")
    elif data == "memo_complex":
        await _start_memo(update, context, "complex")


async def handle_voice_or_audio(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not update.effective_message:
        return

    message = update.effective_message
    voice = message.voice
    audio = message.audio

    if not (voice or audio):
        await message.reply_text("Я ожидаю голосовое сообщение или аудиофайл.")
        return

    if voice:
        file_id = voice.file_id
        filename = build_filename(f"voice_{voice.file_unique_id}", "ogg")
        mime_type = "audio/ogg"
    else:
        file_id = audio.file_id
        filename = audio.file_name or build_filename(f"audio_{audio.file_unique_id}", "mp3")
        mime_type = audio.mime_type

    await context.bot.send_chat_action(chat_id=message.chat_id, action=constants.ChatAction.TYPING)

    try:
        telegram_file = await context.bot.get_file(file_id)
        LOGGER.info("Downloading Telegram file %s", filename)
        file_bytes = await telegram_file.download_as_bytearray()

        transcription = await context.application.bot_data["asr_client"].transcribe(
            bytes(file_bytes), filename, mime_type
        )

        # Голосовые триггеры для выдачи заранее подготовленных шаблонов записок
        lower_text = transcription.lower()

        simple_triggers = [
            "простая записка",
            "простую записку",
            "выдай простую",
            "выдай простую записку",
            "выдать простую записку",
        ]
        complex_triggers = [
            "сложная записка",
            "сложную записку",
            "выдай сложную",
            "выдай сложную записку",
            "выдать сложную записку",
        ]

        if any(trigger in lower_text for trigger in simple_triggers):
            await send_memo_template(message, "simple")
            return
        if any(trigger in lower_text for trigger in complex_triggers):
            await send_memo_template(message, "complex")
            return

        await message.reply_text(transcription)
    except httpx.HTTPError:
        LOGGER.exception("HTTP ошибка при обращении к ASR backend")
        await message.reply_text(
            "Не удалось обработать аудио. Проверьте, что ASR backend доступен и настройки корректны."
        )
    except Exception as exc:  # pylint: disable=broad-except
        LOGGER.exception("Неожиданная ошибка при обработке аудио: %s", exc)
        await message.reply_text("Произошла ошибка при обработке. Попробуйте ещё раз позже.")


async def handle_docx(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not update.effective_message:
        return

    message = update.effective_message
    document = message.document
    if not document:
        return

    mode = context.user_data.get("memo_mode")
    if not mode:
        await message.reply_text("Сначала выберите режим /memo_simple или /memo_complex.")
        return

    file_name = document.file_name or ""
    if not file_name.lower().endswith(".docx"):
        await message.reply_text("Я ожидаю файл Word в формате .docx.")
        return

    await context.bot.send_chat_action(chat_id=message.chat_id, action=constants.ChatAction.TYPING)

    try:
        telegram_file = await context.bot.get_file(document.file_id)
        LOGGER.info("Downloading Word document %s", file_name)
        file_bytes = await telegram_file.download_as_bytearray()

        text = extract_docx_text(bytes(file_bytes))

        docs: list[str] = context.user_data.get("memo_docs") or []
        docs.append(text)
        context.user_data["memo_docs"] = docs

        if len(docs) < 2:
            await message.reply_text("Документ получен. Отправьте второй документ .docx.")
            return

        chat_client: Optional[GroqChatClient] = context.application.bot_data.get("chat_client")
        if not chat_client:
            await message.reply_text(
                "Модуль генерации служебных записок не настроен (chat backend недоступен)."
            )
            context.user_data["memo_docs"] = []
            return

        await message.reply_text("Формирую служебную записку, подождите...")
        memo_text = await chat_client.generate_memo(mode=mode, documents=docs)

        await message.reply_text(memo_text)
        context.user_data["memo_docs"] = []
    except httpx.HTTPError:
        LOGGER.exception("HTTP ошибка при генерации служебной записки")
        await message.reply_text(
            "Не удалось обратиться к LLM для генерации служебной записки. Попробуйте позже."
        )
    except Exception as exc:  # pylint: disable=broad-except
        LOGGER.exception("Ошибка при обработке документов Word: %s", exc)
        await message.reply_text("Произошла ошибка при обработке документов. Попробуйте ещё раз.")


def main() -> None:
    logging.basicConfig(
        format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
        level=logging.INFO,
    )

    logging.getLogger("httpx").setLevel(logging.WARNING)

    bot_token, asr_settings = load_settings()
    provider = asr_settings["provider"]
    model = asr_settings.get("model", "")

    if provider == "groq":
        asr_client = GroqClient(
            base_url=asr_settings["base_url"],
            api_key=asr_settings["api_key"],
            model=asr_settings["model"],
        )
    else:
        asr_client = LMStudioClient(base_url=asr_settings["base_url"], model=asr_settings["model"])

    # Chat-клиент для генерации служебных записок (использует тот же GROQ_API_KEY)
    chat_client: Optional[GroqChatClient] = None
    groq_api_key = os.getenv("GROQ_API_KEY")
    if groq_api_key:
        groq_base_url = os.getenv("GROQ_BASE_URL", "https://api.groq.com/openai/v1").rstrip("/")
        chat_model = os.getenv("GROQ_CHAT_MODEL", "llama-3.3-70b-versatile")
        chat_client = GroqChatClient(
            base_url=groq_base_url,
            api_key=groq_api_key,
            model=chat_model,
        )

    application = (
        ApplicationBuilder()
        .token(bot_token)
        .rate_limiter(AIORateLimiter())
        .build()
    )

    application.bot_data["asr_client"] = asr_client
    application.bot_data["asr_provider"] = provider
    application.bot_data["chat_client"] = chat_client

    application.add_handler(CommandHandler("start", start))
    application.add_handler(CommandHandler("help", help_command))
    application.add_handler(CommandHandler("memo_menu", memo_menu))
    application.add_handler(CommandHandler("memo_simple", memo_simple))
    application.add_handler(CommandHandler("memo_complex", memo_complex))
    application.add_handler(CallbackQueryHandler(memo_button_handler))
    application.add_handler(MessageHandler(filters.VOICE | filters.AUDIO, handle_voice_or_audio))
    application.add_handler(MessageHandler(filters.Document.ALL, handle_docx))

    LOGGER.info("ASR backend: %s (%s)", provider, model)
    LOGGER.info("Bot started. Listening for updates...")
    try:
        asyncio.get_running_loop()
    except RuntimeError:
        loop = asyncio.new_event_loop()
        asyncio.set_event_loop(loop)

    application.run_polling()


if __name__ == "__main__":
    try:
        main()
    except (KeyboardInterrupt, SystemExit):
        LOGGER.info("Bot stopped by user")
