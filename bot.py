import asyncio
import logging
import os
import re
from typing import Optional
import io
import unicodedata

import httpx
from dotenv import load_dotenv
from docx import Document as DocxDocument
from docx.enum.text import WD_ALIGN_PARAGRAPH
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

SIMPLE_MEMO_PROMPT = """
#  ПРОМПТ ДЛЯ ПОДГОТОВКИ ПРОСТОЙ СЛУЖЕБНОЙ ЗАПИСКИ (Promt1_2)
## 1. КОНТЕКСТ И НАЗНАЧЕНИЕ
**Роль:** Ты — главный специалист проектного отдела (ПО) ГАУ МО «Мособлгосэкспертиза».
**Тип документа:** Простая аналитическая служебная записка для заместителя директора.
**Цель:** Кратко и структурированно донести до руководства суть вопроса, основание, анализ и предложения.
**Стиль:** Официально-деловой, профессиональный. Точные формулировки, ссылки на нормативные акты (номер, дата). Без эмоциональных оценок.

## 2. ОБЩАЯ СТРУКТУРА ДОКУМЕНТА
Записка ДОЛЖНА содержать следующие части в указанном порядке:
1. Шапка документа (адресат, наименование организации, название документа «СЛУЖЕБНАЯ ЗАПИСКА», номер и дата).
2. Основание и цель подготовки записки.
3. Констатирующая часть (факты и анализ, опора на исходный документ и при необходимости на НПА).
4. Выводы и предложения.
5. Подпись должностного лица (ФИО, должность, дата).

## 3. ТРЕБОВАНИЯ К КАЧЕСТВУ
1. **Проверка на НПА:** Все формулировки должны проверяться на соответствие действующему законодательству РФ.
2. **Точность ссылок:** НПА указываются полностью: наименование, номер, дата.
3. **Лаконичность:** Избегать избыточных описаний.
4. **Последовательность:** Основание → Факты/Анализ → Выводы → Предложения.
5. **Профессиональная терминология:** Использовать корректные термины из области строительства и экспертизы.
6. **Запрет на копирование:** Не копируй дословно большие фрагменты исходных документов и не вставляй таблицы из них. Используй таблицы и выдержки только как источник данных, а в записке всё пересказывай своими словами сплошным текстом.
**Требование к ИИ:** На основе предоставленных данных сформируй полный текст простой служебной записки, строго соблюдая указанную структуру и требования к качеству и не копируя исходные документы дословно.

## 4. ОФОРМЛЕНИЕ ДОКУМЕНТА (КАК В ОБРАЗЦЕ)
1. В начале документа сделай шапку адресата справа (должность, наименование организации, ФИО получателя).
2. Ниже по центру размести строку **«СЛУЖЕБНАЯ ЗАПИСКА № …»**, следующей строкой дату формата «от 12 января 2026 г.».
3. Слово **«Тема:»** и заголовки основных разделов (**«1. Основание и цель»**, **«2. Констатирующая часть (факты и анализ)»**, **«3. Выводы и предложения»**) выделяй полужирным.
4. Внутри аналитической части и выводов важные слова и фразы (например, **«не являются»**, **«подлежит дополнению»**) тоже выделяй полужирным для акцента.
5. Для перечней используй отдельные строки, начинающиеся со знака «*» (маркированные пункты).
6. Для пометки полужирного текста используй разметку `**так**` (двойные звёздочки вокруг фрагмента); в итоговом документе звёздочки не должны быть видны, должен остаться только выделенный текст.
""".strip()


COMPLEX_MEMO_PROMPT = """
#  ПРОМПТ ДЛЯ ПОДГОТОВКИ СЛОЖНОЙ СЛУЖЕБНОЙ ЗАПИСКИ (Promt2_2)
## 1. КОНТЕКСТ И НАЗНАЧЕНИЕ
**Роль:** Ты — ведущий аналитик учреждения.
**Тип документа:** Расширенная (сложная) служебная записка для руководства.
**Цель:** Подробно проанализировать ситуацию на основе исходного документа, выявить проблемы и риски, обосновать выводы и дать развёрнутые предложения.
**Стиль:** Официально-деловой, с глубоким аналитическим разбором.

## 2. ОБЩАЯ СТРУКТУРА ДОКУМЕНТА
1. Шапка документа (адресат, организация, «СЛУЖЕБНАЯ ЗАПИСКА», номер, дата).
2. Основание и цель подготовки сложной записки.
3. Подробная аналитическая часть (разбор фактов, выявление проблем, возможных последствий).
4. Анализ нормативно-правовой базы (если применимо), со ссылками на НПА.
5. Выводы и предложения (варианты решений, оценка рисков и преимуществ).
6. Подпись должностного лица.

## 3. ТРЕБОВАНИЯ
1. Структура и логика изложения должны быть чёткими и последовательными.
2. Выводы и предложения должны быть напрямую связаны с анализом.
3. Не добавляй фактов, которых нет в исходном документе или явно не следуют из него.
4. Не копируй дословно большие фрагменты исходных документов и не вставляй таблицы из них. Любые таблицы используй только как источник данных; в самой служебной записке информация должна быть изложена текстом.
5. Верни только полный текст сложной служебной записки на русском языке, без комментариев и пояснений.

## 4. ОФОРМЛЕНИЕ ДОКУМЕНТА (КАК В ОБРАЗЦЕ)
1. Структуру записки выстраивай по разделам: **«1. Основание и цель»**, **«2. Констатирующая часть (факты и анализ»**, **«3. Выводы и предложения»**, далее раздел с приложениями.
2. Заголовок **«СЛУЖЕБНАЯ ЗАПИСКА № …»** должен идти по центру, под ним — дата формата «от 12 января 2026 г.», затем строка с темой: **«Тема: …»**.
3. Внутри текста используй полужирное выделение для ключевых фраз и терминов, как в образце: ссылки на постановления, формулировки выводов и т.п.
4. Для перечислений внутри разделов используй отдельные строки, можно с началом `*` для каждого пункта.
5. Для пометки полужирного текста используй разметку `**так**`; в итоговом документе звёздочки не должны быть видны, должен остаться только выделенный текст.
""".strip()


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
        payload = {"model": self.model, "language": "ru"}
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
        payload: dict[str, str] = {"model": self.model, "language": "ru"}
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

    @staticmethod
    def _normalize_model_name(model_name: Optional[str]) -> Optional[str]:
        if not model_name:
            return None
        name = model_name.strip()
        if not name:
            return None
        if "/" in name:
            return name
        if name.startswith("gpt-oss"):
            return f"openai/{name}"
        return name

    def __init__(
        self,
        base_url: str,
        api_key: str,
        model: str,
        legal_model: Optional[str] = None,
        fallback_models: Optional[list[str]] = None,
        timeout: float = 60.0,
    ) -> None:
        self.base_url = base_url.rstrip("/")
        self.api_key = api_key
        normalized_model = self._normalize_model_name(model) or model
        normalized_legal_model = self._normalize_model_name(legal_model)

        self.model = normalized_model
        self.legal_model = normalized_legal_model or normalized_model

        normalized_fallbacks: list[str] = []
        for item in fallback_models or []:
            normalized_item = self._normalize_model_name(item)
            if normalized_item and normalized_item not in normalized_fallbacks:
                normalized_fallbacks.append(normalized_item)
        self.fallback_models = normalized_fallbacks
        self.timeout = timeout

    async def _chat_completion_with_fallback(self, payload: dict) -> dict:
        """Выполнить запрос к чат-модели Groq с поддержкой fallback-моделей.

        Сначала используется текущая основная модель self.model, затем по
        необходимости перебираются модели из self.fallback_models. Переключение
        на успешную fallback-модель запоминается в self.model для будущих
        запросов.
        """

        url = f"{self.base_url}/chat/completions"
        headers = {
            "Authorization": f"Bearer {self.api_key}",
            "Content-Type": "application/json",
        }

        models_to_try: list[str] = []
        if self.model:
            models_to_try.append(self.model)
        for name in self.fallback_models:
            if name and name not in models_to_try:
                models_to_try.append(name)

        if not models_to_try:
            raise RuntimeError("Не заданы модели для обращения к чат backend Groq")

        last_exc: Optional[Exception] = None

        for idx, model_name in enumerate(models_to_try):
            payload["model"] = model_name
            try:
                LOGGER.info("Отправляю запрос к Groq чат-модели: %s", model_name)
                async with httpx.AsyncClient(timeout=self.timeout) as client:
                    response = await client.post(url, headers=headers, json=payload)
                response.raise_for_status()

                # Успешный ответ — возвращаем результат, не меняя self.model.
                # Таким образом, основная модель (например, llama-3.3-70b-versatile)
                # остаётся приоритетной на последующие запросы, а fallback-модели
                # используются только точечно, если основной модели не удалось ответить.
                return response.json()
            except httpx.HTTPStatusError as exc:  # noqa: PERF203
                status_code = getattr(getattr(exc, "response", None), "status_code", None)
                error_details: Optional[str] = None
                response_obj = getattr(exc, "response", None)
                if response_obj is not None:
                    try:
                        error_details = str(response_obj.json())
                    except Exception:  # pylint: disable=broad-except
                        try:
                            error_details = response_obj.text
                        except Exception:  # pylint: disable=broad-except
                            error_details = None

                if error_details:
                    LOGGER.warning(
                        "Groq тело ошибки для модели %s: %s",
                        model_name,
                        error_details[:500],
                    )
                # При 429 (лимит) или 404 (модель недоступна) пробуем следующую модель, если она есть
                if status_code in (429, 404, 400) and idx < len(models_to_try) - 1:
                    LOGGER.warning(
                        "Groq вернул статус %s для модели %s, пробую следующую модель.",
                        status_code,
                        model_name,
                    )
                    last_exc = exc
                    continue
                raise

        if last_exc is not None:
            raise last_exc
        raise RuntimeError("Не удалось выполнить запрос к чат-модели Groq")

    async def generate_memo(self, mode: str, documents: list[str]) -> str:
        """Сгенерировать служебную записку по двум документам.

        mode: "simple" или "complex".
        documents: два больших текстовых блока из DOCX.
        """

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

        body = await self._chat_completion_with_fallback(payload)
        choices = body.get("choices") or []
        if not choices:
            raise ValueError("Groq не вернул варианты ответа для служебной записки")

        content = choices[0]["message"]["content"]
        return content.strip()


    async def enforce_memo_structure(self, draft: str, prompt_text: str) -> str:
        """Проверить и при необходимости жёстко привести структуру записки к структуре из промта.

        Если черновик уже полностью соответствует структуре и требованиям промта,
        модель может вернуть текст без изменений.
        """

        system_prompt = (
            "Ты редактор служебных записок. У тебя есть подробный промт с описанием структуры документа "
            "и черновик записки. Твоя задача — убедиться, что черновик полностью следует структуре и ключевым "
            "требованиям промта. Если структура уже соблюдена, верни текст без изменений. Если нет — перепиши "
            "текст, добавив недостающие разделы и приведя порядок и заголовки разделов к виду, описанному в промте. "
            "Не добавляй новых фактов, которых нет в черновике или которые явно не следуют из него."
        )

        user_lines: list[str] = [
            "=== ПРОМПТ С ТРЕБОВАНИЯМИ К СТРУКТУРЕ ===",
            prompt_text.strip(),
            "",
            "=== ЧЕРНОВИК СЛУЖЕБНОЙ ЗАПИСКИ ===",
            draft.strip(),
            "",
            (
                "Проверь и при необходимости перепиши черновик так, чтобы он строго соответствовал структуре и "
                "требованиям промта. Верни только окончательный текст служебной записки."
            ),
        ]

        user_content = "\n".join(user_lines)

        payload = {
            "model": self.model,
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_content},
            ],
        }

        body = await self._chat_completion_with_fallback(payload)
        choices = body.get("choices") or []
        if not choices:
            raise ValueError("Groq не вернул варианты ответа при структурной проверке служебной записки")

        content = choices[0]["message"]["content"]
        return content.strip()

    async def generate_prompted_memo(
        self,
        prompt_text: str,
        source_texts: list[str],
        appendix_info: Optional[str] = None,
    ) -> str:
        """Подготовить служебную записку по одному или нескольким документам и заранее заданному промту."""

        url = f"{self.base_url}/chat/completions"
        system_prompt = (
            "Ты эксперт по служебным запискам. Соблюдай предоставленный промт, структуру и стиль. "
            "Все ссылки на нормативные документы проверяй на соответствие. "
            "в соответствии с требованиями к структуре, стилю и оформлению. Не добавляй фактов, которых нет в исходных документах."
        )

        # Ограничиваем общий объём исходных текстов, чтобы не упираться
        # в лимиты длины сообщений у моделей Groq и не получать 400
        # "Please reduce the length of the messages or completion.".
        limited_sources: list[str] = []
        max_total_chars = 12000
        count = max(1, len(source_texts))
        per_doc_limit = max_total_chars // count

        for idx, text in enumerate(source_texts, start=1):
            if not text:
                limited_sources.append("")
                continue
            cleaned = text.strip()
            if len(cleaned) > per_doc_limit:
                LOGGER.warning(
                    "Исходный документ %s обрезан с %s до %s символов для соблюдения лимита модели Groq",
                    idx,
                    len(cleaned),
                    per_doc_limit,
                )
                cleaned = cleaned[:per_doc_limit]
            limited_sources.append(cleaned)

        sources_parts: list[str] = []
        for idx, text in enumerate(limited_sources, start=1):
            if not text:
                continue
            sources_parts.append(f"=== ИСХОДНЫЙ ДОКУМЕНТ {idx} ===\n{text}")

        sources_block = "\n\n".join(sources_parts) if sources_parts else ""

        user_content_lines: list[str] = [
            prompt_text,
            "",
        ]
        if appendix_info:
            user_content_lines.append(
                "Список приложений (исходных документов), которые нужно отразить в разделе «Приложения» служебной записки:"
            )
            user_content_lines.append(appendix_info)
            user_content_lines.append("")

        user_content_lines.append(
            "Ниже приведены исходные материалы (1–5 ссылочных документов и основной рабочий документ пользователя)."
        )
        if sources_block:
            user_content_lines.append(sources_block)
        user_content_lines.append("")
        final_instruction = (
            "Подготовь итоговый текст служебной записки строго по требованиям из промта, учитывая ВСЕ исходные документы."
        )
        if appendix_info:
            final_instruction += (
                " В конце добавь раздел «Приложения», где кратко перечисли указанные документы без детального пересказа."
            )
        user_content_lines.append(final_instruction)
        user_content = "\n".join(user_content_lines)

        payload = {
            "model": self.model,
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_content},
            ],
        }

        body = await self._chat_completion_with_fallback(payload)
        choices = body.get("choices") or []
        if not choices:
            raise ValueError("Groq не вернул варианты ответа для промта служебной записки")

        content = choices[0]["message"]["content"]
        return content.strip()


    async def refine_memo_with_examples(self, draft: str, examples: list[str]) -> str:
        """Уточнить/переписать черновик служебной записки с опорой на один или несколько образцов пользователя."""

        if not examples:
            return draft.strip()

        url = f"{self.base_url}/chat/completions"
        system_prompt = (
            "Ты редактор служебных записок. У тебя есть один или несколько образцов идеально оформленных записок "
            "пользователя и черновик записки, подготовленный ИИ. Твоя задача — проанализировать образцы, понять их "
            "структуру, стиль и уровень формализации и переписать черновик так, чтобы он по структуре и стилю "
            "максимально соответствовал образцу, но не копировал текст дословно. Возвращай только окончательный текст "
            "служебной записки на русском языке без комментариев и пояснений."
        )

        parts: list[str] = []
        for idx, text in enumerate(examples, start=1):
            if not text:
                continue
            parts.append(f"=== ОБРАЗЕЦ ЗАПИСКИ {idx} ===\n{text.strip()}")

        examples_block = "\n\n".join(parts) if parts else ""

        user_lines: list[str] = []
        if examples_block:
            user_lines.append(examples_block)
        user_lines.append("")
        user_lines.append("=== ЧЕРНОВИК ЗАПИСКИ (ИИ) ===")
        user_lines.append(draft.strip())
        user_lines.append("")
        user_lines.append(
            "Перепиши черновик, чтобы он соответствовал структуре и стилю образца(ов), но не повторял текст "
            "буквально. Верни только финальный текст служебной записки."
        )

        user_content = "\n".join(user_lines)

        payload = {
            "model": self.model,
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_content},
            ],
        }

        try:
            body = await self._chat_completion_with_fallback(payload)
        except httpx.HTTPError as exc:  # noqa: PERF203
            # Если все модели в цепочке (основная + fallbacks) вернули ошибку
            # (например, окончательный 429 по лимиту), не срываем весь
            # сценарий формирования записки, а просто пропускаем этап
            # уточнения по образцам и возвращаем исходный черновик.
            LOGGER.warning(
                "Пропускаю уточнение служебной записки по образцам из-за ошибки Groq (использую исходный черновик): %s",
                exc,
            )
            return draft.strip()

        choices = body.get("choices") or []
        if not choices:
            raise ValueError("Groq не вернул варианты ответа при уточнении служебной записки")

        content = choices[0]["message"]["content"]
        return content.strip()


    async def check_legal_quality(self, draft: str, mode: str, prompt_text: str) -> str:
        """Проверить юридическую корректность и оформление текста служебной записки.

        Использует отдельную (при наличии) модель для юридической проверки. Если такой
        модели нет, использует основную модель чата.
        """

        url = f"{self.base_url}/chat/completions"
        model_name = self.legal_model or self.model
        mode_label = "простая" if mode == "simple" else "сложная"

        system_prompt = (
            "Ты опытный юрист, специализирующийся на подготовке и проверке служебных записок. "
            "Твоя задача — проверить текст записки на юридическую корректность формулировок, ссылок на НПА, "
            "отсутствие внутренних противоречий и соответствие официально-деловому стилю. При необходимости "
            "скорректируй формулировки, но не изменяй фактическое содержание и не придумывай новые факты."
        )

        user_lines: list[str] = [
            f"Тип служебной записки: {mode_label}.",
            "",
            "Ниже приведены ключевые требования к структуре и содержанию (промт):",
            prompt_text.strip(),
            "",
            "Ниже приведён текст служебной записки, подготовленный ИИ. ",
            (
                "Проверь юридическую корректность, при необходимости перепиши отдельные формулировки, чтобы они "
                "соответствовали требованиям промта и действующему законодательству РФ. Верни только окончательный "
                "текст служебной записки без комментариев и пояснений."
            ),
            "",
            "=== ТЕКСТ СЛУЖЕБНОЙ ЗАПИСКИ ===",
            draft.strip(),
        ]

        user_content = "\n".join(user_lines)

        payload = {
            "model": model_name,
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_content},
            ],
        }

        headers = {
            "Authorization": f"Bearer {self.api_key}",
            "Content-Type": "application/json",
        }

        # Небольшой встроенный retry при 429 от Groq, чтобы не срывать юр-проверку
        max_retries = 2
        for attempt in range(max_retries + 1):
            try:
                async with httpx.AsyncClient(timeout=self.timeout) as client:
                    response = await client.post(url, headers=headers, json=payload)
                response.raise_for_status()
                body = response.json()
                choices = body.get("choices") or []
                if not choices:
                    raise ValueError(
                        "Groq не вернул варианты ответа при юридической проверке служебной записки"
                    )
                content = choices[0]["message"]["content"]
                return content.strip()
            except httpx.HTTPStatusError as exc:  # noqa: PERF203
                status_code = getattr(getattr(exc, "response", None), "status_code", None)
                if status_code == 429 and attempt < max_retries:
                    # Простой backoff перед повтором
                    await asyncio.sleep(2 * (attempt + 1))
                    continue
                raise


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


def _is_markdown_table_separator(line: str) -> bool:
    stripped = line.strip()
    if "|" not in stripped:
        return False
    cleaned = stripped.replace("|", "").replace(":", "").replace(" ", "")
    if not cleaned:
        return False
    return set(cleaned) <= {"-"}


def _split_markdown_table_row(line: str) -> list[str]:
    raw_parts = line.strip().strip("|").split("|")
    return [part.strip() for part in raw_parts]


def _convert_markdown_tables_to_text(text: str) -> str:
    lines = text.splitlines()
    output: list[str] = []

    idx = 0
    while idx < len(lines):
        line = lines[idx]
        if "|" in line and idx + 1 < len(lines) and _is_markdown_table_separator(lines[idx + 1]):
            header = _split_markdown_table_row(line)
            idx += 2
            while idx < len(lines) and "|" in lines[idx] and lines[idx].strip():
                row = _split_markdown_table_row(lines[idx])
                rest = " ".join([c for c in row[1:] if c]).strip()
                first_cell = row[0].strip() if row else ""
                header_first = header[0].strip() if header else ""
                if first_cell and rest:
                    if header_first:
                        output.append(f"{header_first} {first_cell} — {rest}")
                    else:
                        output.append(f"{first_cell} — {rest}")
                else:
                    joined = " ".join([c for c in row if c]).strip()
                    if joined:
                        output.append(joined)
                idx += 1
            continue

        output.append(line)
        idx += 1

    return "\n".join(output).strip()


def _add_formatted_paragraph(document, line: str, base_style, base_alignment) -> None:
    """Добавить абзац в документ с учётом простой разметки (**жирный**, заголовок, списки).

    Поддерживается:
    - `**...**` для полужирного текста;
    - автоматическое центрирование строки с "СЛУЖЕБНАЯ ЗАПИСКА";
    - простые списки, начинающиеся со знака "* ".
    """

    text_line = line.rstrip("\n")
    if not text_line:
        document.add_paragraph("")
        return

    stripped_left = text_line.lstrip()
    is_bullet = False
    bullet_text = stripped_left
    if stripped_left.startswith("* "):
        is_bullet = True
        bullet_text = stripped_left[2:]

    paragraph = document.add_paragraph()

    if is_bullet:
        try:
            paragraph.style = "List Bullet"
        except Exception:  # pylint: disable=broad-except
            if base_style is not None:
                paragraph.style = base_style
    elif base_style is not None:
        paragraph.style = base_style

    # Центрируем заголовок служебной записки
    if "СЛУЖЕБНАЯ ЗАПИСКА" in text_line.upper():
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif base_alignment in (WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.JUSTIFY, None):
        paragraph.alignment = base_alignment

    content = bullet_text if is_bullet else text_line

    parts = re.split(r"(\*\*.*?\*\*)", content)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            text = part[2:-2]
            if not text:
                continue
            run = paragraph.add_run(text)
            run.bold = True
        else:
            paragraph.add_run(part)


def docx_bytes_from_text(text: str) -> io.BytesIO:
    """Сформировать DOCX-файл из готового текста."""

    text = _convert_markdown_tables_to_text(text)
    document = DocxDocument()
    if document.paragraphs:
        p = document.paragraphs[0]._element
        p.getparent().remove(p)

    for line in text.splitlines():
        _add_formatted_paragraph(document, line, None, None)

    buffer = io.BytesIO()
    document.save(buffer)
    buffer.seek(0)
    return buffer


def get_user_template_path() -> Optional[str]:
    """Определить путь к DOCX-шаблону пользователя для форматирования служебных записок."""

    # 1) Явный путь в .env
    env_path = (os.getenv("USER_MEMO_TEMPLATE_FILE") or "").strip()
    if env_path:
        if not os.path.isabs(env_path):
            base_dir = os.path.dirname(os.path.abspath(__file__))
            env_path = os.path.abspath(os.path.join(base_dir, env_path))
        if os.path.isfile(env_path):
            return env_path

    # 2) Первая найденная служебная записка в папке USER на рабочем столе
    base_dir = os.path.dirname(os.path.abspath(__file__))
    default_folder = os.path.abspath(os.path.join(base_dir, "..", "..", "USER"))
    if os.path.isdir(default_folder):
        candidates = [
            os.path.join(default_folder, name)
            for name in sorted(os.listdir(default_folder))
            if name.lower().endswith(".docx")
        ]
        for path in candidates:
            if os.path.isfile(path):
                return path

    return None


def memo_docx_from_text_with_user_template(text: str) -> io.BytesIO:
    """Сформировать DOCX служебной записки, используя пользовательский шаблон для форматирования, если он есть."""

    text = _convert_markdown_tables_to_text(text)
    template_path = get_user_template_path()
    if not template_path:
        return docx_bytes_from_text(text)

    try:
        document = DocxDocument(template_path)

        # Забираем базовый стиль и выравнивание из первого непустого абзаца
        base_style = None
        base_alignment = None
        # Сначала пытаемся опереться на базовый стиль Normal, чтобы не подхватывать
        # выравнивание из каких‑то специальных заголовков или таблиц.
        try:
            base_style = document.styles["Normal"]
            base_alignment = base_style.paragraph_format.alignment
        except KeyError:
            for para in document.paragraphs:
                if para.text and para.style is not None:
                    base_style = para.style
                    base_alignment = para.alignment
                    break

        # Удаляем все таблицы из шаблона, чтобы образцовые таблицы не попадали в итоговый документ
        for table in list(document.tables):
            tbl = table._element
            parent = tbl.getparent()
            if parent is not None:
                parent.remove(tbl)

        # Очищаем основной текст документа (параграфы тела)
        for para in list(document.paragraphs):
            p = para._element
            parent = p.getparent()
            if parent is not None:
                parent.remove(p)

        # Записываем новый текст, стараясь сохранить базовый стиль и добавить простое форматирование
        for line in text.splitlines():
            _add_formatted_paragraph(document, line, base_style, base_alignment)

        buffer = io.BytesIO()
        document.save(buffer)
        buffer.seek(0)
        return buffer
    except Exception as exc:  # pylint: disable=broad-except
        LOGGER.exception("Не удалось применить пользовательский шаблон служебной записки: %s", exc)
        return docx_bytes_from_text(text)


def load_reference_texts_for_mode(mode: str) -> list[str]:
    """Загрузить тексты ссылочных DOCX-документов для указанного режима записки."""

    paths = _get_reference_paths_for_mode(mode)

    texts: list[str] = []
    for path in paths:
        if not os.path.isfile(path):
            LOGGER.warning("Файл ссылочного документа не найден: %s", path)
            continue
        try:
            with open(path, "rb") as f:
                data = f.read()
            text = extract_docx_text(data)
            if text:
                texts.append(text)
        except Exception as exc:  # pylint: disable=broad-except
            LOGGER.exception("Не удалось прочитать ссылочный документ %s: %s", path, exc)

    return texts


def _auto_reference_paths_from_desktop(folder_name: str) -> list[str]:
    """Найти до 5 DOCX-файлов в указанной папке на рабочем столе пользователя."""

    # Опираемся на расположение самого проекта: файл bot.py лежит в папке
    #   C:\Users\Vladimir\Desktop\Т   агент\lm_telegram_bot
    # Следовательно, рабочий стол — это два уровня выше.
    base_dir = os.path.dirname(os.path.abspath(__file__))
    desktop = os.path.abspath(os.path.join(base_dir, "..", ".."))
    base = os.path.join(desktop, folder_name)
    if not os.path.isdir(base):
        return []

    docx_files: list[str] = []
    for name in sorted(os.listdir(base)):
        if not name.lower().endswith(".docx"):
            continue
        docx_files.append(os.path.join(base, name))
        if len(docx_files) >= 5:
            break

    return docx_files


def _get_reference_paths_for_mode(mode: str) -> list[str]:
    if mode == "simple":
        env_name = "SIMPLE_MEMO_REFERENCE_FILES"
    elif mode == "complex":
        env_name = "COMPLEX_MEMO_REFERENCE_FILES"
    else:
        return []

    base_dir = os.path.dirname(os.path.abspath(__file__))

    # 1) Пытаемся учесть явные пути из .env (если они заданы),
    #    нормализуя их относительно корня проекта.
    paths: list[str] = []
    raw = (os.getenv(env_name) or "").strip()
    if raw:
        parts = [p.strip() for p in re.split(r"[;,]", raw) if p.strip()]
        for part in parts[:5]:
            path = part
            if not os.path.isabs(path):
                path = os.path.join(base_dir, path)
            if path not in paths:
                paths.append(path)

    # 2) Автоматически добавляем все DOCX из папки DOC рядом с bot.py,
    #    чтобы можно было просто менять файлы без правки .env.
    doc_dir = os.path.join(base_dir, "DOC")
    if os.path.isdir(doc_dir):
        for name in sorted(os.listdir(doc_dir)):
            if not name.lower().endswith(".docx"):
                continue
            full = os.path.join(doc_dir, name)
            if full not in paths:
                paths.append(full)
            if len(paths) >= 5:
                break

    if paths:
        return paths[:5]

    # 3) Запасной вариант для простой записки: старая папка на рабочем столе.
    if mode == "simple":
        return _auto_reference_paths_from_desktop("исходные документы для 3й команды(простой)")
    return []


def build_reference_appendix_list_for_mode(mode: str) -> str:
    paths = _get_reference_paths_for_mode(mode)
    lines: list[str] = []
    for idx, path in enumerate(paths, start=1):
        name = os.path.basename(path) if path else ""
        if not name:
            continue
        lines.append(f"{idx}) {name}")
    return "\n".join(lines).strip()


def load_user_example_texts(max_files: int = 3) -> list[str]:
    """Загрузить тексты пользовательских образцов служебных записок из указанных файлов или папки USER."""

    raw = (os.getenv("USER_MEMO_EXAMPLE_FILES") or "").strip()
    paths: list[str] = []

    if raw:
        parts = [p.strip() for p in re.split(r"[;,]", raw) if p.strip()]
        for part in parts[:max_files]:
            path = part
            if not os.path.isabs(path):
                base_dir = os.path.dirname(os.path.abspath(__file__))
                candidate = os.path.abspath(os.path.join(base_dir, path))
                if os.path.isfile(candidate):
                    path = candidate
            paths.append(path)
    else:
        base_dir = os.path.dirname(os.path.abspath(__file__))
        default_folder = os.path.abspath(os.path.join(base_dir, "..", "..", "USER"))
        if os.path.isdir(default_folder):
            for name in sorted(os.listdir(default_folder)):
                if name.lower().endswith(".docx"):
                    paths.append(os.path.join(default_folder, name))
                    if len(paths) >= max_files:
                        break

    texts: list[str] = []
    for path in paths[:max_files]:
        if not os.path.isfile(path):
            LOGGER.warning("Файл образца служебной записки не найден: %s", path)
            continue
        try:
            with open(path, "rb") as f:
                data = f.read()
            text = extract_docx_text(data)
            if text:
                texts.append(text)
        except Exception as exc:  # pylint: disable=broad-except
            LOGGER.exception("Не удалось прочитать образец служебной записки %s: %s", path, exc)

    return texts


def text_contains_any(text: str, fragments: tuple[str, ...]) -> bool:
    """Проверить, что хотя бы один фрагмент встречается в тексте."""

    return any(fragment in text for fragment in fragments)


def text_contains_all(text: str, fragments: tuple[str, ...]) -> bool:
    """Проверить, что все указанные фрагменты встречаются в тексте."""

    return all(fragment in text for fragment in fragments)


def _find_latest_promt_file(base_name: str) -> Optional[str]:
    base_dir = os.path.dirname(os.path.abspath(__file__))
    promt_dir = os.path.join(base_dir, "Promt")
    if not os.path.isdir(promt_dir):
        return None

    best_path: Optional[str] = None
    best_version = -1

    for name in os.listdir(promt_dir):
        if not name.lower().endswith(".docx"):
            continue
        stem, _ext = os.path.splitext(name)

        # Поддерживаем как "Promt1.1", так и "Prompt1.1" (частая опечатка).
        normalized_stem = stem.replace("Prompt", "Promt")
        normalized_base = base_name.replace("Prompt", "Promt")
        if not normalized_stem.startswith(normalized_base):
            continue

        version = 0
        if "_" in stem:
            suffix = stem.split("_", 1)[1]
            try:
                version = int(suffix)
            except ValueError:
                continue

        if version > best_version:
            best_version = version
            best_path = os.path.join(promt_dir, name)

    return best_path


def normalize_voice_text(text: str) -> str:
    """Привести распознанный текст к форме, удобной для поиска триггеров."""

    normalized = unicodedata.normalize("NFKD", text)
    normalized = "".join(ch for ch in normalized if not unicodedata.combining(ch))
    lower = normalized.lower()

    latin_to_cyr = str.maketrans(
        {
            "a": "а",
            "b": "б",
            "c": "к",
            "d": "д",
            "e": "е",
            "f": "ф",
            "g": "г",
            "h": "х",
            "i": "и",
            "j": "й",
            "k": "к",
            "l": "л",
            "m": "м",
            "n": "н",
            "o": "о",
            "p": "п",
            "q": "к",
            "r": "р",
            "s": "с",
            "t": "т",
            "u": "у",
            "v": "в",
            "w": "в",
            "x": "кс",
            "y": "ы",
            "z": "з",
        }
    )
    return lower.translate(latin_to_cyr)


def matches_template_request(text: str, adjectives: tuple[str, ...]) -> bool:
    """Определить, что пользователь просит выдать шаблон (упоминание шаблона + действие)."""

    verbs = ("выдай", "отправ", "пришл", "сброс", "покаж", "нужна", "нужен", "дай")
    nouns = ("шаблон", "образец")

    has_adj = any(adj in text for adj in adjectives)
    has_verb = text_contains_any(text, verbs)
    has_noun = text_contains_any(text, nouns)
    return has_adj and has_verb and has_noun


def get_memo_template_path(mode: str) -> str:
    """Получить путь к шаблону служебной записки из переменных окружения."""

    if mode == "simple":
        env_raw = (os.getenv("SIMPLE_MEMO_TEMPLATE_PATH") or "").strip()
        base_dir = os.path.dirname(os.path.abspath(__file__))
        if env_raw:
            candidate = env_raw
            if not os.path.isabs(candidate):
                candidate = os.path.join(base_dir, candidate)
            if os.path.isfile(candidate):
                return candidate
        # По договорённости: простая записка хранится в файлах вида
        #   Promt1.1.docx, Promt1.1_1.docx, Promt1.1_2.docx, ...
        latest = _find_latest_promt_file("Promt1.1")
        if latest:
            return latest
        return os.path.join(base_dir, "Promt", "Promt1.1.docx")
    if mode == "complex":
        env_raw = (os.getenv("COMPLEX_MEMO_TEMPLATE_PATH") or "").strip()
        base_dir = os.path.dirname(os.path.abspath(__file__))
        if env_raw:
            candidate = env_raw
            if not os.path.isabs(candidate):
                candidate = os.path.join(base_dir, candidate)
            if os.path.isfile(candidate):
                return candidate
        # Сложная записка хранится в файлах вида
        #   Promt1.c1.docx, Promt1.c1_1.docx, Promt1.c1_2.docx, ...
        latest = _find_latest_promt_file("Promt1.c1")
        if latest:
            return latest
        return os.path.join(base_dir, "Promt", "Promt1.c1.docx")
    raise ValueError(f"Неизвестный режим шаблона: {mode}")


async def process_simple_doc(
    document_bytes: bytes,
    file_name: str,
    message,
    context: ContextTypes.DEFAULT_TYPE,
    precomputed_text: Optional[str] = None,
) -> bool:
    """Сформировать простую служебную записку из одного DOCX и отправить результат."""

    chat_client: Optional[GroqChatClient] = context.application.bot_data.get("chat_client")
    if not chat_client:
        await message.reply_text(
            "Генерация служебной записки недоступна (chat backend не настроен). Попробуйте позже."
        )
        return False

    text = precomputed_text if precomputed_text is not None else extract_docx_text(document_bytes)
    await message.reply_text("Обрабатываю документ и формирую простую служебную записку по вашему документу, подождите...")
    source_texts = [text]
    # Базовый черновик по промту
    memo_text = await chat_client.generate_prompted_memo(
        prompt_text=SIMPLE_MEMO_PROMPT,
        source_texts=source_texts,
    )

    # Жёсткая проверка и выравнивание структуры по промту
    memo_text = await chat_client.enforce_memo_structure(
        draft=memo_text,
        prompt_text=SIMPLE_MEMO_PROMPT,
    )

    # Юридическая проверка и доработка формулировок
    try:
        await message.reply_text(
            "Проверяю текст служебной записки юридическим редактором, подождите..."
        )
        memo_text = await chat_client.check_legal_quality(
            draft=memo_text,
            mode="simple",
            prompt_text=SIMPLE_MEMO_PROMPT,
        )
    except httpx.HTTPError as exc:  # noqa: PERF203 - важна ветка по статус-коду
        status_code = getattr(getattr(exc, "response", None), "status_code", None)
        if status_code == 429:
            LOGGER.warning("Пропускаю юридическую проверку простой записки из-за лимита Groq: %s", exc)
            await message.reply_text(
                "Юридический редактор временно недоступен (ограничение запросов Groq). "
                "Записка будет отправлена без дополнительной юр-проверки."
            )
        elif status_code == 404:
            LOGGER.warning(
                "Пропускаю юридическую проверку простой записки: модель Groq для юр-проверки не найдена (%s)",
                exc,
            )
            await message.reply_text(
                "Юридический редактор временно недоступен (модель Groq для юр-проверки не найдена). "
                "Проверьте значение GROQ_LEGAL_MODEL в .env. Записка будет отправлена без дополнительной юр-проверки."
            )
        else:
            raise
    doc_buffer = memo_docx_from_text_with_user_template(memo_text)
    output_name = os.path.splitext(file_name)[0] + "_simple_ready.docx"
    await message.reply_document(
        document=InputFile(doc_buffer, filename=output_name),
        caption="Готовая простая служебная записка",
    )
    return True


async def process_complex_doc(
    document_bytes: bytes,
    file_name: str,
    message,
    context: ContextTypes.DEFAULT_TYPE,
    precomputed_text: Optional[str] = None,
) -> bool:
    """Сформировать сложную служебную записку из одного DOCX и отправить результат."""

    chat_client: Optional[GroqChatClient] = context.application.bot_data.get("chat_client")
    if not chat_client:
        await message.reply_text(
            "Генерация служебной записки недоступна (chat backend не настроен). Попробуйте позже."
        )
        return False

    text = precomputed_text if precomputed_text is not None else extract_docx_text(document_bytes)
    await message.reply_text("Обрабатываю документ и формирую сложную служебную записку по вашему документу, подождите...")
    source_texts = [text]
    # Базовый черновик по промту
    memo_text = await chat_client.generate_prompted_memo(
        prompt_text=COMPLEX_MEMO_PROMPT,
        source_texts=source_texts,
    )

    # Жёсткая проверка и выравнивание структуры по промту
    memo_text = await chat_client.enforce_memo_structure(
        draft=memo_text,
        prompt_text=COMPLEX_MEMO_PROMPT,
    )

    # Юридическая проверка и доработка формулировок
    try:
        await message.reply_text(
            "Проверяю текст служебной записки юридическим редактором, подождите..."
        )
        memo_text = await chat_client.check_legal_quality(
            draft=memo_text,
            mode="complex",
            prompt_text=COMPLEX_MEMO_PROMPT,
        )
    except httpx.HTTPError as exc:  # noqa: PERF203
        status_code = getattr(getattr(exc, "response", None), "status_code", None)
        if status_code == 429:
            LOGGER.warning("Пропускаю юридическую проверку сложной записки из-за лимита Groq: %s", exc)
            await message.reply_text(
                "Юридический редактор временно недоступен (ограничение запросов Groq). "
                "Записка будет отправлена без дополнительной юр-проверки."
            )
        elif status_code == 404:
            LOGGER.warning(
                "Пропускаю юридическую проверку сложной записки: модель Groq для юр-проверки не найдена (%s)",
                exc,
            )
            await message.reply_text(
                "Юридический редактор временно недоступен (модель Groq для юр-проверки не найдена). "
                "Проверьте значение GROQ_LEGAL_MODEL в .env. Записка будет отправлена без дополнительной юр-проверки."
            )
        else:
            raise
    doc_buffer = memo_docx_from_text_with_user_template(memo_text)
    output_name = os.path.splitext(file_name)[0] + "_complex_ready.docx"
    await message.reply_document(
        document=InputFile(doc_buffer, filename=output_name),
        caption="Готовая сложная служебная записка",
    )
    return True


async def process_simple_db_memo(message, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Сформировать простую служебную записку только по базе ссылочных DOCX-документов."""

    chat_client: Optional[GroqChatClient] = context.application.bot_data.get("chat_client")
    if not chat_client:
        await message.reply_text(
            "Генерация служебной записки недоступна (chat backend не настроен). Попробуйте позже."
        )
        return

    reference_texts = load_reference_texts_for_mode("simple")
    if not reference_texts:
        await message.reply_text(
            "Не найдены исходные DOCX-документы для простой записки. "
            "Укажите пути в переменной SIMPLE_MEMO_REFERENCE_FILES в файле .env."
        )
        return

    await message.reply_text(
        "Формирую простую служебную записку по базе исходных документов, подождите..."
    )

    appendix_info = build_reference_appendix_list_for_mode("simple")

    # Базовый черновик по промту с явным списком приложений
    memo_text = await chat_client.generate_prompted_memo(
        prompt_text=SIMPLE_MEMO_PROMPT,
        source_texts=reference_texts,
        appendix_info=appendix_info or None,
    )

    # Попытка уточнить текст по реальному образцу пользователя (папка USER или переменная USER_MEMO_EXAMPLE_FILES)
    user_examples = load_user_example_texts()
    if user_examples:
        await message.reply_text(
            "Сверяю текст с образцом пользователя и уточняю стиль служебной записки, подождите..."
        )
        memo_text = await chat_client.refine_memo_with_examples(draft=memo_text, examples=user_examples)

    # Финальное выравнивание структуры по промту
    memo_text = await chat_client.enforce_memo_structure(
        draft=memo_text,
        prompt_text=SIMPLE_MEMO_PROMPT,
    )

    # Юридическая проверка и доработка формулировок
    try:
        await message.reply_text(
            "Проверяю текст служебной записки юридическим редактором, подождите..."
        )
        memo_text = await chat_client.check_legal_quality(
            draft=memo_text,
            mode="simple",
            prompt_text=SIMPLE_MEMO_PROMPT,
        )
    except httpx.HTTPError as exc:  # noqa: PERF203
        status_code = getattr(getattr(exc, "response", None), "status_code", None)
        if status_code == 429:
            LOGGER.warning(
                "Пропускаю юридическую проверку простой записки (режим базы DOC) из-за лимита Groq: %s",
                exc,
            )
            await message.reply_text(
                "Юридический редактор временно недоступен (ограничение запросов Groq). "
                "Записка по базе документов будет отправлена без дополнительной юр-проверки."
            )
        elif status_code == 404:
            LOGGER.warning(
                "Пропускаю юридическую проверку простой записки (режим базы DOC): модель Groq для юр-проверки не найдена (%s)",
                exc,
            )
            await message.reply_text(
                "Юридический редактор временно недоступен (модель Groq для юр-проверки не найдена). "
                "Проверьте значение GROQ_LEGAL_MODEL в .env. Записка по базе документов будет отправлена без дополнительной юр-проверки."
            )
        else:
            raise

    doc_buffer = memo_docx_from_text_with_user_template(memo_text)
    output_name = "simple_memo_from_db.docx"
    await message.reply_document(
        document=InputFile(doc_buffer, filename=output_name),
        caption="Готовая простая служебная записка по базе документов",
    )


async def process_complex_db_memo(message, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Сформировать сложную служебную записку по базе ссылочных DOCX-документов."""

    chat_client: Optional[GroqChatClient] = context.application.bot_data.get("chat_client")
    if not chat_client:
        await message.reply_text(
            "Генерация служебной записки недоступна (chat backend не настроен). Попробуйте позже."
        )
        return

    reference_texts = load_reference_texts_for_mode("complex") or load_reference_texts_for_mode("simple")
    if not reference_texts:
        await message.reply_text(
            "Не найдены исходные DOCX-документы для сложной записки. "
            "Укажите пути в переменных COMPLEX_MEMO_REFERENCE_FILES или SIMPLE_MEMO_REFERENCE_FILES в файле .env."
        )
        return

    await message.reply_text(
        "Формирую сложную служебную записку по базе исходных документов, подождите..."
    )

    appendix_info = build_reference_appendix_list_for_mode("complex") or build_reference_appendix_list_for_mode("simple")

    # Базовый черновик по промту с явным списком приложений
    memo_text = await chat_client.generate_prompted_memo(
        prompt_text=COMPLEX_MEMO_PROMPT,
        source_texts=reference_texts,
        appendix_info=appendix_info or None,
    )

    # Попытка уточнить текст по реальному образцу пользователя (папка USER или переменная USER_MEMO_EXAMPLE_FILES)
    user_examples = load_user_example_texts()
    if user_examples:
        await message.reply_text(
            "Сверяю текст с образцом пользователя и уточняю стиль сложной служебной записки, подождите..."
        )
        memo_text = await chat_client.refine_memo_with_examples(draft=memo_text, examples=user_examples)

    # Финальное выравнивание структуры по промту
    memo_text = await chat_client.enforce_memo_structure(
        draft=memo_text,
        prompt_text=COMPLEX_MEMO_PROMPT,
    )

    # Юридическая проверка и доработка формулировок
    try:
        await message.reply_text(
            "Проверяю текст сложной служебной записки юридическим редактором, подождите..."
        )
        memo_text = await chat_client.check_legal_quality(
            draft=memo_text,
            mode="complex",
            prompt_text=COMPLEX_MEMO_PROMPT,
        )
    except httpx.HTTPError as exc:  # noqa: PERF203
        status_code = getattr(getattr(exc, "response", None), "status_code", None)
        if status_code == 429:
            LOGGER.warning(
                "Пропускаю юридическую проверку сложной записки (режим базы DOC) из-за лимита Groq: %s",
                exc,
            )
            await message.reply_text(
                "Юридический редактор временно недоступен (ограничение запросов Groq). "
                "Сложная записка по базе документов будет отправлена без дополнительной юр-проверки."
            )
        elif status_code == 404:
            LOGGER.warning(
                "Пропускаю юридическую проверку сложной записки (режим базы DOC): модель Groq для юр-проверки не найдена (%s)",
                exc,
            )
            await message.reply_text(
                "Юридический редактор временно недоступен (модель Groq для юр-проверки не найдена). "
                "Проверьте значение GROQ_LEGAL_MODEL в .env. Сложная записка по базе документов будет отправлена без дополнительной юр-проверки."
            )
        else:
            raise

    doc_buffer = memo_docx_from_text_with_user_template(memo_text)
    output_name = "complex_memo_from_db.docx"
    await message.reply_document(
        document=InputFile(doc_buffer, filename=output_name),
        caption="Готовая сложная служебная записка по базе документов",
    )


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

        normalized_text = normalize_voice_text(transcription)
        LOGGER.info("ASR transcription: %s | normalized: %s", transcription, normalized_text)

        # Поддержка двухшагового ввода "команда" -> "первое/второе".
        # Если пользователь сначала говорит только "команда", а затем отдельно
        # "первое" или "второе", мы запомним префикс команды в user_data и
        # сочтём такую пару эквивалентной фразе "первая команда" / "вторая команда".
        pending_prefix = bool(context.user_data.get("pending_voice_command_prefix"))
        has_command_word = "команд" in normalized_text

        # 1) Команда подготовки простой записки по базе исходных документов
        # Ключевая фраза: «выполни простую записку по базе документов» (и близкие варианты)
        # или коротко «третья команда».
        simple_db_processing = text_contains_all(
            normalized_text, ("выполн", "прост", "запис", "баз", "документ")
        ) or text_contains_all(
            normalized_text, ("трет", "команд")
        )

        if simple_db_processing:
            await process_simple_db_memo(message=message, context=context)
            return

        # 2) Голосовые «команда 1/2» → запуск Prompt1/Prompt2 по базе документов.
        # Дополнительно учитываем ситуацию, когда пользователь сказал "команда"
        # в предыдущем сообщении, а затем отдельно "первое" / "второе", а также
        # короткие сообщения вида "первый" / "второе" без слова "команда".
        has_first_marker = text_contains_any(normalized_text, ("перв", "1", "один"))
        has_second_marker = text_contains_any(normalized_text, ("втор", "2", "два"))

        first_command = (has_command_word and has_first_marker) or (pending_prefix and has_first_marker)
        second_command = (has_command_word and has_second_marker) or (pending_prefix and has_second_marker)

        # Короткие одно-два слова "первый" / "первое" или "второй" / "второе"
        # считаем командами сами по себе, чтобы не требовать обязательного слова
        # "команда". Это как раз ваш сценарий с голосом "Первый".
        token_count = len(normalized_text.split())
        if not first_command and has_first_marker and token_count <= 3:
            first_command = True
        if not second_command and has_second_marker and token_count <= 3:
            second_command = True

        # Обновляем флаг ожидаемой команды: если сейчас прозвучало только слово
        # "команда" без номера, запомним его. После срабатывания конкретной
        # команды флаг сбрасываем.
        if has_command_word and not (has_first_marker or has_second_marker):
            context.user_data["pending_voice_command_prefix"] = True
        elif first_command or second_command:
            context.user_data.pop("pending_voice_command_prefix", None)

        if first_command:
            await process_simple_db_memo(message=message, context=context)
            return

        if second_command:
            await process_complex_db_memo(message=message, context=context)
            return

        # 3) Команды выдачи шаблонов (выдай/подготовь простую/сложную записку)
        if matches_template_request(normalized_text, ("прост", "простая", "простую")):
            await send_memo_template(message, "simple")
            return
        if matches_template_request(normalized_text, ("слож", "сложная", "сложную")):
            await send_memo_template(message, "complex")
            return

        # 4) Команды подготовки простой/сложной записки по документам из заранее подготовленной папки
        action_keywords = ("подготов", "сдел", "сформир", "оформ", "состав")
        doc_keywords = ("документ", "докум", "файл", "материал")
        simple_keywords = ("прост", "простую", "простая", "простень", "легк", "базов")
        complex_keywords = ("слож", "сложную", "сложная", "подроб", "расшир", "детал", "пожар")

        simple_single = (
            text_contains_any(normalized_text, action_keywords)
            and "запис" in normalized_text
            and text_contains_any(normalized_text, simple_keywords)
            and text_contains_any(normalized_text, doc_keywords)
        )
        complex_single = (
            text_contains_any(normalized_text, action_keywords)
            and "запис" in normalized_text
            and text_contains_any(normalized_text, complex_keywords)
            and text_contains_any(normalized_text, doc_keywords)
        )

        if simple_single:
            await process_simple_db_memo(message=message, context=context)
            return

        if complex_single:
            await process_complex_db_memo(message=message, context=context)
            return

        await message.reply_text(transcription)
    except httpx.HTTPError:
        LOGGER.exception("HTTP ошибка при обращении к внешнему backend (ASR/LLM)")
        await message.reply_text(
            "Не удалось обработать аудио или выполнить запрос к модели. "
            "Проверьте, что ASR/LLM backend доступен и настройки корректны."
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

    doc_processing_mode = context.user_data.get("doc_review_mode")
    memo_mode = context.user_data.get("memo_mode")

    file_name = document.file_name or ""
    if not file_name.lower().endswith(".docx"):
        await message.reply_text("Я ожидаю файл Word в формате .docx.")
        return

    await context.bot.send_chat_action(chat_id=message.chat_id, action=constants.ChatAction.TYPING)

    try:
        telegram_file = await context.bot.get_file(document.file_id)
        LOGGER.info("Downloading Word document %s", file_name)
        file_bytes = await telegram_file.download_as_bytearray()
        file_bytes = bytes(file_bytes)

        if memo_mode:
            text = extract_docx_text(file_bytes)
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
            memo_text = await chat_client.generate_memo(mode=memo_mode, documents=docs)

            await message.reply_text(memo_text)
            context.user_data["memo_docs"] = []
            return

        context.user_data.pop("pending_docx", None)
        await message.reply_text(
            "Сейчас загрузка файлов Word используется только для режимов /memo_simple и /memo_complex."
        )
        return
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
        legal_model = os.getenv("GROQ_LEGAL_MODEL") or None

        # Fallback-модели для случаев, когда основная модель (например, llama-3.3-70b-versatile)
        # упирается в лимиты (429) или становится недоступна. Задаются через
        # переменную окружения GROQ_CHAT_MODEL_FALLBACKS в виде списка имён моделей
        # через запятую/точку с запятой.
        raw_fallbacks = (os.getenv("GROQ_CHAT_MODEL_FALLBACKS") or "").strip()
        fallback_models: list[str] = []
        if raw_fallbacks:
            for part in re.split(r"[;,]", raw_fallbacks):
                name = part.strip()
                if name:
                    fallback_models.append(name)

        chat_client = GroqChatClient(
            base_url=groq_base_url,
            api_key=groq_api_key,
            model=chat_model,
            legal_model=legal_model,
            fallback_models=fallback_models,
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
