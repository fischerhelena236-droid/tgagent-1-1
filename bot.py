import asyncio
import logging
import os
import re
from datetime import datetime
from typing import Optional
import io
import unicodedata
import urllib.parse
import xml.etree.ElementTree as ET

import httpx
from dotenv import load_dotenv
from docx import Document as DocxDocument
from docx.enum.text import WD_ALIGN_PARAGRAPH
from playwright.async_api import async_playwright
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
6. Приложение (если есть).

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

## 5. ПРИЛОЖЕНИЕ (ЕСЛИ ЕСТЬ)
1. Если во входных данных присутствует раздел `=== ПРИЛОЖЕНИЯ К ЗАПИСКЕ ===` с перечнем документов, в конце итоговой служебной записки ОБЯЗАТЕЛЬНО добавь отдельный раздел **«Приложение»**.
2. В разделе «Приложение» перечисли все документы из блока `=== ПРИЛОЖЕНИЯ К ЗАПИСКЕ ===` в отдельном списке по одному документу в строке.
3. Для каждого документа используй формат, близкий к шаблону: `1. [Название документа] — [количество листов/формат]`.
4. Не придумывай новые документы и не удаляй документы, указанные во входном разделе `=== ПРИЛОЖЕНИЯ К ЗАПИСКЕ ===`. Если информация о количестве листов или формате во входных данных отсутствует, оставь только название документа.
5. Если раздел `=== ПРИЛОЖЕНИЯ К ЗАПИСКЕ ===` во входных данных отсутствует, не добавляй раздел «Приложение» в итоговую записку.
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
7. Приложение (если есть).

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

## 5. ПРИЛОЖЕНИЕ (ЕСЛИ ЕСТЬ)
1. Если во входных данных присутствует раздел `=== ПРИЛОЖЕНИЯ К ЗАПИСКЕ ===` с перечнем документов, в конце сложной служебной записки ОБЯЗАТЕЛЬНО добавь отдельный раздел **«Приложение»**.
2. В разделе «Приложение» перечисли все документы из блока `=== ПРИЛОЖЕНИЯ К ЗАПИСКЕ ===` в виде нумерованного перечня.
3. Для каждого документа используй формат, близкий к шаблону: `1. [Название документа] — [количество листов/формат]`.
4. Не придумывай новые документы и не удаляй документы, указанные во входном разделе `=== ПРИЛОЖЕНИЯ К ЗАПИСКЕ ===`. Если информация о количестве листов или формате во входных данных отсутствует, оставь только название документа.
5. Если раздел `=== ПРИЛОЖЕНИЯ К ЗАПИСКЕ ===` во входных данных отсутствует, не добавляй раздел «Приложение» в итоговую сложную записку.
""".strip()


REPORT_PROMPT = """
#  ПРОМПТ ДЛЯ ПОДГОТОВКИ ДОКЛАДА ПО СЛУЖЕБНОЙ ЗАПИСКЕ (Promt3.d_1)

## 1. КОНТЕКСТ И НАЗНАЧЕНИЕ
**Роль:** Ты — специалист, готовящий устный или письменный доклад для руководства на основе уже готовой служебной записки.
**Тип документа:** Сжатый, но содержательный доклад по результатам служебной записки.
**Цель:** Кратко и структурированно донести до руководства основание, ситуацию, выводы и предложения из служебной записки, с учётом, при наличии, дополнительных материалов.
**Стиль:** Официально-деловой, рассчитанный на устное озвучивание.

## 2. СТРУКТУРА ДОКУМЕНТА
Доклад ДОЛЖЕН содержать следующие части в указанном порядке:
1. Основание и цель подготовки доклада (по служебной записке).
2. Констатирующая часть: ключевые факты и выводы, сгруппированные в 2–4 смысловых блока.
3. Выводы и предложения для руководства.
4. Перечень источников: служебная записка и, при наличии, дополнительные материалы.

## 3. ИСПОЛЬЗОВАНИЕ ИСТОЧНИКОВ
1. Основным источником является текст служебной записки, который будет приведён ниже.
2. Дополнительные материалы (например, результаты интернет-поиска) могут быть приведены отдельно.
3. Если дополнительные материалы НЕ переданы, явно укажи в разделе «Перечень источников», что внешние материалы не использовались.
4. Не выдумывай ссылки на документы и источники, которых нет в предоставленных материалах.

## 4. ФОРМАТ ОТВЕТА
1. Верни только полный текст доклада на русском языке без служебных комментариев.
2. Разбей текст на абзацы, удобные для чтения и устного доклада.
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

        try:
            async with httpx.AsyncClient(timeout=self.timeout) as client:
                response = await client.post(url, headers=headers, data=payload, files=files)
            response.raise_for_status()
        except httpx.HTTPStatusError as exc:  # noqa: PERF203
            response_obj = getattr(exc, "response", None)
            status_code = getattr(response_obj, "status_code", None)

            try:
                error_body = response_obj.text if response_obj is not None else "<no response>"
            except Exception:  # pylint: disable=broad-except
                error_body = "<error while reading response body>"

            try:
                LOGGER.error(
                    "Groq ASR transcription failed (status=%s, model=%s): %s",
                    status_code,
                    self.model,
                    (error_body or "").strip()[:2000],
                )
            except Exception:  # pylint: disable=broad-except
                pass

            raise

        body = response.json()
        text = body.get("text")
        if not text:
            raise ValueError("Groq не вернул поле 'text'")
        return text.strip()


class _BrokenGroqChatClient:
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

    def __init__(self, *args, **kwargs) -> None:
        """Заглушка сломанного клиента, не используется."""
        pass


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
            "скорректируй формулировки, но не изменяй фактическое содержание и не придумывай новые факты. "
            "Если в промте предусмотрен раздел \"Приложение\" или в тексте есть ссылки на НПА и исходные документы, "
            "убедись, что в конце итоговой служебной записки есть корректно оформленный раздел \"Приложение\". В нём должны быть перечислены: "
            "(1) все нормативные правовые акты (законы, постановления, ГОСТ и т.п.), на которые ссылается текст записки, с полным наименованием, номером и датой; "
            "(2) если в тексте уже присутствует перечень исходных документов или приложений — сохрани и приведи его в структурированном виде. "
            "Не придумывай новые НПА или документы, которых нет в самом тексте записки или промте."
        )

        user_lines: list[str] = [
            f"Тип служебной записки: {mode_label}.",
            "",
            "Ниже приведены ключевые требования к структуре и содержанию (промт):",
            prompt_text.strip(),
            "",
            "Ниже приведён текст служебной записки, подготовленный ИИ. ",
            (
                "Проверь юридическую корректность и полноту обоснования, при необходимости перепиши отдельные формулировки, чтобы они "
                "соответствовали требованиям промта и действующему законодательству РФ. В констатирующей части и в выводах используй уже указанные "
                "в материалах нормативные акты для усиления доказательной базы: при необходимости добавляй формулировки со ссылками на конкретные нормы "
                "и краткие цитаты с указанием источника. Предложения и мероприятия, особенно в разделе 3.2, оформи в сдержанной, нейтральной, "
                "рекомендательной форме. Верни только окончательный текст служебной записки без комментариев и пояснений."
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

    async def generate_copilot2_document(
        self,
        base_text: str,
        promt2_text: str,
        copilot_text: str,
        extra_materials: Optional[str] = None,
    ) -> str:
        """Подготовить новый документ по сценарию Promt2 + Promp Capilot_2 на основе исходного текста.

        Для этой задачи всегда используется модель openai/gpt-oss-120b, чтобы
        задействовать более мощный LLM именно для сложной аналитики.
        """

        url = f"{self.base_url}/chat/completions"
        # Для сценария Copilot2 всегда используем модель openai/gpt-oss-120b.
        model_name = "openai/gpt-oss-120b"

        system_prompt = (
            "Ты эксперт по подготовке аналитических докладов для руководства и служебных записок. "
            "У тебя есть подробный промт Promt2 с требованиями к структуре и содержанию, "
            "а также отдельный документ Promp Capilot_2 с дополнительными инструкциями по оформлению и подаче материала. "
            "Твоя задача — на основе исходного текста подготовить новый аналитический доклад для руководства, который "
            "одновременно соответствует требованиям Promt2 и указаниям Promp Capilot_2. Не добавляй фактов, явно не "
            "следующих из исходного текста, и не придумывай ссылки на документы или источники, которых нет в материалах."
        )

        cleaned_base = (base_text or "").strip()
        max_base_chars = 12000
        if len(cleaned_base) > max_base_chars:
            LOGGER.warning(
                "Исходный текст для сценария Copilot2 обрезан с %s до %s символов для соблюдения лимита модели Groq",
                len(cleaned_base),
                max_base_chars,
            )
            cleaned_base = cleaned_base[:max_base_chars]

        user_lines: list[str] = [
            "=== ПРОМПТ Promt2 (требования к документу) ===",
            (promt2_text or "").strip() or "[Текст Promt2 отсутствует]",
            "",
            "=== ДОКУМЕНТ Promp Capilot_2 (дополнительные инструкции) ===",
            (copilot_text or "").strip() or "[Текст Promp Capilot_2 отсутствует]",
            "",
            "=== ИСХОДНЫЙ ТЕКСТ ДЛЯ НОВОГО ДОКУМЕНТА ===",
            cleaned_base or "[Исходный текст отсутствует]",
        ]

        if extra_materials:
            cleaned_extra = extra_materials.strip()
            if cleaned_extra:
                user_lines.extend(
                    [
                        "",
                        "=== ДОПОЛНИТЕЛЬНЫЕ МАТЕРИАЛЫ (в т.ч. из веб-поиска) ===",
                        cleaned_extra,
                        "",
                        (
                            "Используй дополнительные материалы только для уточнения и дополнения анализа по теме доклада. "
                            "Темы веб-источников не являются отдельными самостоятельными разделами доклада и не должны "
                            "становиться его основной структурой. Не придумывай ссылки на документы и источники, которых нет "
                            "в исходных материалах, и не искажай факты, приведённые в служебной записке или докладе."
                        ),
                        "",
                        (
                            "Если среди дополнительных материалов есть блоки вида '=== ВЕБ-ИСТОЧНИК N ===', "
                            "в итоговом документе в разделе 'ПРИЛОЖЕНИЕ' после всех внутренних документов "
                            "добавь отдельные пункты для каждого такого веб-источника. Для каждого N сформируй "
                            "строку формата 'Веб-источник N: <краткое название> — <URL>', продолжая нумерацию "
                            "приложений по порядку (например: 9., 10., 11. и т.д.). Если URL в материале не указан, "
                            "в строке укажи только краткое название без URL. Не добавляй новые веб-источники или номера N, "
                            "которых нет среди переданных блоков '=== ВЕБ-ИСТОЧНИК N ==='."
                        ),
                        "",
                        (
                            "Когда ты используешь в основном тексте конкретный факт, вывод или формулировку, явно "
                            "опирающуюся на веб-источник N (из блоков '=== ВЕБ-ИСТОЧНИК N ==='), по возможности добавь "
                            "в конце соответствующего предложения краткую пометку в круглых скобках вида "
                            "'(по данным Веб-источника N)'. Не злоупотребляй: достаточно нескольких таких пометок "
                            "на весь документ, только там, где вклад веб-источника действительно существенный. "
                            "В одном из первых абзацев доклада (после описания основания и цели) добавь отдельное "
                            "краткое предложение вида 'При подготовке доклада использованы дополнительные материалы из "
                            "открытых веб-источников (веб-поиск)'."
                        ),
                    ]
                )

        user_lines.extend(
            [
                "",
                (
                    "Подготовь новый доклад на русском языке для руководства, который строго следует структуре и "
                    "требованиям из Promt2 и одновременно учитывает все релевантные указания из Promp Capilot_2. Документ "
                    "должен быть оформлен именно как доклад (а не как служебная записка), но при этом сохранять требуемую "
                    "структуру разделов. Верни только финальный текст нового доклада без комментариев и пояснений."
                ),
            ]
        )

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

        # Делаем небольшой retry при 429, как и в юридической проверке.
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
                        "Groq не вернул варианты ответа при генерации документа по сценарию Copilot2"
                    )
                content = choices[0]["message"]["content"]
                return content.strip()
            except httpx.HTTPStatusError as exc:  # noqa: PERF203
                status_code = getattr(getattr(exc, "response", None), "status_code", None)
                if status_code == 429 and attempt < max_retries:
                    await asyncio.sleep(2 * (attempt + 1))
                    continue
                raise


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
        secondary_api_key: Optional[str] = None,
    ) -> None:
        self.base_url = base_url.rstrip("/")
        self.api_key = api_key
        # Дополнительный API-ключ Groq для распределения нагрузки по минутным лимитам
        # (например, для части шагов пайплайна служебной записки).
        self.secondary_api_key = secondary_api_key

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

        # Краткие уведомления о переключении между моделями Groq.
        self.recent_model_warnings: list[str] = []

        # Последняя фактически использованная модель (для логов).
        self.last_used_model: Optional[str] = None

        # Последний контекст вызова для ключевых команд (1/2/3/4) для последующего debug-анализа.
        # Ключи: "cmd1", "cmd2", "cmd3", "cmd4"; значения: dict с полями
        # {"title", "system_prompt", "user_content", "response_text"}.
        self.last_command_context: dict[str, dict[str, str]] = {}

        self._current_usage: dict[str, int] = {}

    def reset_usage_counters(self) -> None:
        self._current_usage = {}

    def get_usage_counters(self) -> dict[str, int]:
        return dict(self._current_usage)

    def _accumulate_usage_from_body(self, body: dict) -> None:
        if not isinstance(body, dict):
            return
        usage = body.get("usage") or {}
        if not isinstance(usage, dict):
            return
        for key in ("prompt_tokens", "completion_tokens", "total_tokens"):
            value = usage.get(key)
            if isinstance(value, int):
                self._current_usage[key] = self._current_usage.get(key, 0) + value

        debug_path = (os.getenv("GROQ_DEBUG_MD_FILE") or "").strip()
        if debug_path:
            base_dir = os.path.dirname(os.path.abspath(__file__))
            if not os.path.isabs(debug_path):
                debug_path = os.path.join(base_dir, debug_path)
        self.debug_md_path = debug_path

        instructions_path = (os.getenv("GROQ_DEBUG_INSTRUCTIONS_MD_FILE") or "").strip()
        if instructions_path:
            base_dir = os.path.dirname(os.path.abspath(__file__))
            if not os.path.isabs(instructions_path):
                instructions_path = os.path.join(base_dir, instructions_path)
        self.debug_instructions_md_path = instructions_path

    def _get_short_model_label(self) -> str:
        """Вернуть короткое имя модели для логов (например, Lama70B, GPT120B)."""

        model_name = self.last_used_model or self.model or ""
        if not model_name:
            return "unknown-model"

        short = model_name.split("/")[-1]
        lower = short.lower()
        if "llama" in lower and "70b" in lower:
            return "Lama70B"
        if "gpt-oss-120b" in lower:
            return "GPT120B"
        return short

    def consume_model_warnings(self) -> list[str]:
        """Вернуть и очистить накопленные предупреждения о переключении моделей."""

        warnings = list(self.recent_model_warnings)
        self.recent_model_warnings.clear()
        return warnings

    async def _chat_completion_with_fallback(self, payload: dict, api_key: Optional[str] = None) -> dict:
        """Выполнить запрос к чат-модели Groq с поддержкой fallback-моделей.

        Параметр api_key позволяет при необходимости выполнить запрос через
        альтернативный ключ (второй аккаунт Groq), чтобы распределить
        минутные лимиты между аккаунтами.
        """

        url = f"{self.base_url}/chat/completions"

        models_chain: list[str] = [self.model] + list(self.fallback_models or [])
        last_exc: Optional[Exception] = None

        effective_api_key = api_key or self.api_key
        if not effective_api_key:
            raise RuntimeError("Groq API key is not configured")

        for idx, model_name in enumerate(models_chain):
            payload_with_model = dict(payload)
            payload_with_model["model"] = model_name

            headers = {
                "Authorization": f"Bearer {effective_api_key}",
                "Content-Type": "application/json",
            }

            try:
                async with httpx.AsyncClient(timeout=self.timeout) as client:
                    response = await client.post(url, headers=headers, json=payload_with_model)
                response.raise_for_status()
                body = response.json()

                self.last_used_model = model_name

                if idx > 0:
                    warning = (
                        "Во время генерации текста произошёл автоматический переход на резервную "
                        f"модель Groq: {model_name}. Возможно, основная модель временно недоступна "
                        "или достигнут лимит запросов."
                    )
                    self.recent_model_warnings.append(warning)

                self._accumulate_usage_from_body(body)
                return body
            except httpx.HTTPStatusError as exc:  # noqa: PERF203
                last_exc = exc
                response_obj = getattr(exc, "response", None)
                status_code = getattr(response_obj, "status_code", None)

                # Подробно логируем тело ответа Groq при ошибках, чтобы понять причину 400.
                try:
                    error_body = response_obj.text if response_obj is not None else "<no response>"
                except Exception:  # pylint: disable=broad-except
                    error_body = "<error while reading response body>"

                # Для ошибок, которые мы можем обработать переходом на резервную модель,
                # понижаем уровень логирования до WARNING. ERROR оставляем только
                # для окончательных сбоев, когда fallback недоступен или не помогает.
                try:
                    log_fn = LOGGER.error
                    if status_code in (429, 404, 500) and idx + 1 < len(models_chain):
                        log_fn = LOGGER.warning
                    log_fn(
                        "Groq chat completion failed (status=%s, model=%s): %s",
                        status_code,
                        model_name,
                        (error_body or "").strip()[:2000],
                    )
                except Exception:  # pylint: disable[broad-except]
                    # Если даже логирование не удалось, не прерываем дальнейшую обработку.
                    pass

                if status_code in (429, 404, 500) and idx + 1 < len(models_chain):
                    await asyncio.sleep(1.0)
                    continue
                raise
            except httpx.HTTPError as exc:  # noqa: PERF203
                last_exc = exc
                if idx + 1 < len(models_chain):
                    await asyncio.sleep(1.0)
                    continue
                raise

        if last_exc is not None:
            raise last_exc
        raise RuntimeError("Не удалось выполнить запрос к чат-модели Groq")

    def _debug_log_interaction(
        self,
        title: str,
        system_prompt: str,
        user_content: str,
        response_text: Optional[str],
        skip_output: bool = False,
    ) -> None:
        """Записать в Markdown запрос к модели и (опционально) её ответ.

        Файл задаётся переменной окружения GROQ_DEBUG_MD_FILE. Если она пустая,
        логирование отключено.
        """

        try:
            timestamp = datetime.now().strftime("%Y-%m-%d %H.%M")

            try:
                model_label = self._get_short_model_label()
            except Exception:  # pylint: disable=broad-except
                model_label = getattr(self, "model", "") or "unknown-model"

            lower_title = (title or "").lower()
            if "command3" in lower_title or "report" in lower_title:
                command_label = "Команда 3"
            elif "command4" in lower_title or "copilot2" in lower_title:
                command_label = "Команда 4"
            else:
                command_label = "Команда 1/2"

            # Определяем логический номер команды для last_command_context.
            cmd_key: Optional[str] = None
            if "command4" in lower_title or "copilot2" in lower_title:
                cmd_key = "cmd4"
            elif "command3" in lower_title or "report" in lower_title:
                cmd_key = "cmd3"
            elif "mode=simple" in lower_title:
                cmd_key = "cmd1"
            elif "mode=complex" in lower_title:
                cmd_key = "cmd2"
            elif "command1/2" in lower_title or "memo generation" in lower_title or "memo refinement" in lower_title:
                # Запасной вариант: считаем как первую команду, если явного режима нет.
                cmd_key = "cmd1"

            if cmd_key:
                try:
                    self.last_command_context[cmd_key] = {
                        "title": title,
                        "system_prompt": system_prompt,
                        "user_content": user_content,
                        "response_text": response_text or "",
                    }
                except Exception:  # pylint: disable=broad-except
                    # Ошибки при сохранении debug-контекста не должны ломать основной поток.
                    pass

            header_line = f"\n\n## {timestamp} {model_label} {command_label}\n"

            # Пытаемся дополнительно подсветить в логе, какие DOC-файлы были источниками.
            # Для этого извлекаем раздел "=== ПРИЛОЖЕНИЯ К ЗАПИСКЕ ===" из user_content
            # (он формируется на основе файлов из папки DOC и переменных окружения).
            doc_debug_block = ""
            try:
                marker = "=== ПРИЛОЖЕНИЯ К ЗАПИСКЕ ==="
                idx = user_content.find(marker)
                if idx != -1:
                    tail = user_content[idx + len(marker) :]
                    # Ищем следующий раздел уровня "===" (если есть), чтобы не захватить лишний текст.
                    next_marker_idx = tail.find("=== ")
                    section = tail[:next_marker_idx] if next_marker_idx != -1 else tail
                    section = section.strip()
                    if section:
                        doc_debug_block = (
                            "=== DEBUG: ИСХОДНЫЕ ДОКУМЕНТЫ (по разделу 'ПРИЛОЖЕНИЯ К ЗАПИСКЕ') ===\n"
                            + section
                            + "\n\n"
                        )
            except Exception:  # pylint: disable=broad-except
                doc_debug_block = ""

            input_parts = [
                header_line,
                "\n### Вход\n",
                "```text\n",
            ]

            if doc_debug_block:
                input_parts.append(doc_debug_block)

            input_parts.extend(
                [
                    "=== SYSTEM PROMPT ===\n",
                    system_prompt,
                    "\n\n=== USER CONTENT ===\n",
                    user_content,
                    "\n```\n",
                ]
            )

            # Если путь к debug-файлу не настроен, только обновляем last_command_context.
            if not getattr(self, "debug_md_path", ""):
                return

            parts = list(input_parts)

            if not skip_output:
                parts.extend(
                    [
                        "\n### Выход\n",
                        "```text\n",
                        response_text or "[no response]",
                        "\n```\n",
                    ]
                )

            os.makedirs(os.path.dirname(self.debug_md_path), exist_ok=True)
            with open(self.debug_md_path, "a", encoding="utf-8") as f:
                f.write("".join(parts))
        except Exception:  # pylint: disable=broad-except
            LOGGER.exception("Не удалось записать Markdown-лог взаимодействия с моделью Groq")

    async def _debug_log_instruction_analysis(
        self,
        title: str,
        system_prompt: str,
        user_content: str,
        response_text: Optional[str],
        command_number: Optional[int] = None,
    ) -> None:
        # Запускаем анализ, если включён хотя бы один из логов
        if not (
            getattr(self, "debug_instructions_md_path", "")
            or getattr(self, "debug_md_path", "")
        ):
            return

        analysis_system_prompt = (
            "Ты аналитик работы ИИ. Тебе дан system prompt, user content и ответ модели. "
            "Проанализируй, КАК именно модель применила инструкции и исходные данные. "
            "Отвечай по-русски. Структуру ответа оформи строго в виде нумерованных пунктов 1–5 "
            "с жирными заголовками, как в примере ниже:\n\n"
            "1. **Входные источники**:\n"
            "   - Перечисли все входные источники, которые видны во входных данных: system prompt, user content, исходные тексты документов, перечень приложений и т.п. "
            "Кратко подпиши, что это за блоки.\n"
            "2. **Использование источников**:\n"
            "   - Для каждого источника объясни, как он использован в ответе: какие части текста перенесены почти дословно, какие сокращены, "
            "переформулированы или объединены. Если какой-то источник почти не использован — скажи об этом.\n"
            "3. **Структурные изменения**:\n"
            "   - Опиши, что модель добавила или изменила в структуре документа (шапка, заголовки разделов, выводы, перечни и т.п.).\n"
            "4. **Новые факты**:\n"
            "   - Отдельно укажи, появились ли новые факты, которых нет во входных данных. Если появились — перечисли их; если нет — так и напиши.\n"
            "5. **Степень отличия выхода от входа**:\n"
            "   - Оцени степень отличия выхода от входа: \"почти без изменений\", \"умеренные изменения\" или \"существенная переработка\". "
            "Если выход почти совпадает с входом, честно напиши, что модель практически ничего не изменила, и это может быть проблемой.\n"
            "Не придумывай новых фактов о пользователе или организации; опирайся только на system prompt, user content и ответ модели."
        )

        joined_text = (
            "=== SYSTEM PROMPT ===\n"
            f"{system_prompt}\n\n"
            "=== USER CONTENT ===\n"
            f"{user_content}\n\n"
            "=== MODEL RESPONSE ===\n"
            f"{response_text or ''}"
        )

        # Ограничиваем объём текста для анализа инструкций, чтобы экономить токены Groq.
        # 2500 символов обычно достаточно, чтобы уловить суть промта и ответа модели.
        max_chars = 2500
        if len(joined_text) > max_chars:
            joined_text = joined_text[:max_chars]

        payload = {
            "messages": [
                {"role": "system", "content": analysis_system_prompt},
                {
                    "role": "user",
                    "content": (
                        "Проанализируй следующий промт и ответ модели и выполни задание по инструкциям выше:\n\n"
                        + joined_text
                    ),
                },
            ]
        }

        try:
            body = await self._chat_completion_with_fallback(payload, api_key=self.secondary_api_key)
            choices = body.get("choices") or []
            if not choices:
                raise RuntimeError("Пустой ответ при анализе инструкций LLM")
            analysis_text = choices[0]["message"]["content"].strip()

            timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

            try:
                model_label = self._get_short_model_label()
            except Exception:  # pylint: disable=broad-except
                model_label = getattr(self, "model", "") or "unknown-model"

            if command_number is not None:
                command_label = f"Команда {command_number}"
            else:
                command_label = "Команда ?"

            debug_header = f"\n\n## {timestamp} {model_label} {command_label} DEBUG\n"

            # Подробный анализ в отдельном файле (если он настроен)
            if getattr(self, "debug_instructions_md_path", ""):
                parts = [
                    f"\n\n## {title} – разбор промта и инструкций ({timestamp})\n",
                    "\n### Анализ работы модели\n",
                    "```text\n",
                    analysis_text,
                    "\n```\n",
                ]

                os.makedirs(os.path.dirname(self.debug_instructions_md_path), exist_ok=True)
                with open(self.debug_instructions_md_path, "a", encoding="utf-8") as f:
                    f.write("".join(parts))

            # Краткий раздел "Рассуждение" и итоговый "Выход" в основном debug-файле (если он настроен)
            if getattr(self, "debug_md_path", ""):
                try:
                    md_parts = [
                        debug_header,
                        "\n### Вход\n",
                        "```text\n",
                        "=== SYSTEM PROMPT ===\n",
                        system_prompt,
                        "\n\n=== USER CONTENT ===\n",
                        user_content,
                        "\n```\n",
                        "\n### Рассуждение\n",
                        "```text\n",
                        analysis_text,
                        "\n```\n",
                        "\n### Выход\n",
                        "```text\n",
                        response_text or "[no response]",
                        "\n```\n",
                    ]
                    os.makedirs(os.path.dirname(self.debug_md_path), exist_ok=True)
                    with open(self.debug_md_path, "a", encoding="utf-8") as f2:
                        f2.write("".join(md_parts))
                except Exception:  # pylint: disable=broad-except
                    LOGGER.exception(
                        "Не удалось дописать раздел 'Рассуждение' в основной Markdown-лог"
                    )
        except Exception as exc:  # pylint: disable=broad-except
            LOGGER.exception("Не удалось записать Markdown-лог анализа инструкций LLM")

            # Даже при ошибке добавляем краткое пояснение в основной лог,
            # чтобы было видно, что анализ не выполнен.
            timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            fallback_text = (
                "Автоматический анализ действий модели не выполнен из-за технической ошибки при обращении к Groq. "
                "Ориентируйтесь по разделам 'ВХОД 1', 'ВХОД 2' и 'ВЫХОД' выше для самостоятельного анализа. "
                f"Технические детали: {exc!r}"
            )

            if getattr(self, "debug_instructions_md_path", ""):
                try:
                    parts = [
                        f"\n\n## {title} – разбор промта и инструкций ({timestamp})\n",
                        "\n### Анализ работы модели (не выполнен)\n",
                        "```text\n",
                        fallback_text,
                        "\n```\n",
                    ]
                    os.makedirs(os.path.dirname(self.debug_instructions_md_path), exist_ok=True)
                    with open(self.debug_instructions_md_path, "a", encoding="utf-8") as f:
                        f.write("".join(parts))
                except Exception:  # pylint: disable=broad-except
                    LOGGER.exception(
                        "Не удалось записатьfallback-анализ инструкций в дополнительный Markdown-лог"
                    )

            if getattr(self, "debug_md_path", ""):
                try:
                    md_parts = [
                        "\n### Вход\n",
                        "```text\n",
                        "=== SYSTEM PROMPT ===\n",
                        system_prompt,
                        "\n\n=== USER CONTENT ===\n",
                        user_content,
                        "\n```\n",
                        "\n### Рассуждение\n",
                        "```text\n",
                        fallback_text,
                        "\n```\n",
                        "\n### Выход\n",
                        "```text\n",
                        response_text or "[no response]",
                        "\n```\n",
                    ]
                    os.makedirs(os.path.dirname(self.debug_md_path), exist_ok=True)
                    with open(self.debug_md_path, "a", encoding="utf-8") as f2:
                        f2.write("".join(md_parts))
                except Exception:  # pylint: disable=broad-except
                    LOGGER.exception(
                        "Не удалось дописать fallback-раздел 'Рассуждение' в основной Markdown-лог"
                    )

    async def generate_memo(self, mode: str, documents: list[str]) -> str:
        """Сгенерировать служебную записку по одному или нескольким исходным документам."""

        if mode not in {"simple", "complex"}:
            raise ValueError(f"Неизвестный режим служебной записки: {mode}")

        system_prompt = SIMPLE_MEMO_PROMPT if mode == "simple" else COMPLEX_MEMO_PROMPT

        cleaned_docs: list[str] = []
        for idx, text in enumerate(documents, start=1):
            if not text:
                continue
            cleaned_docs.append(f"=== ИСХОДНЫЙ ДОКУМЕНТ {idx} ===\n{text.strip()}")

        user_lines: list[str] = [
            "Ниже приведены один или несколько исходных документов, на основе которых нужно подготовить служебную записку.",
            "Не копируй их дословно, а формируй новую записку по структуре промта.",
            "",
        ]
        if cleaned_docs:
            user_lines.append("\n\n".join(cleaned_docs))
        else:
            user_lines.append("[Исходные документы отсутствуют]")

        user_content = "\n".join(user_lines)

        payload = {
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_content},
            ],
        }

        # Черновик по исходным документам всегда генерируем через основной ключ Groq.
        body = await self._chat_completion_with_fallback(payload)
        choices = body.get("choices") or []
        if not choices:
            raise ValueError("Groq не вернул варианты ответа при генерации служебной записки")

        content = choices[0]["message"]["content"]
        memo_text = content.strip()

        self._debug_log_interaction(
            title=f"Memo generation (mode={mode})",
            system_prompt=system_prompt,
            user_content=user_content,
            response_text=memo_text,
            skip_output=True,
        )

        return memo_text

    async def generate_prompted_memo(
        self,
        prompt_text: str,
        source_texts: list[str],
        appendix_info: Optional[list[str]] = None,
    ) -> str:
        """Сгенерировать служебную записку по явному тексту промта и исходным документам."""

        system_prompt = (
            "Ты помощник по подготовке служебных записок. Строго следуй структуре и требованиям промта. "
            "На вход тебе могут передаваться несколько исходных документов по одной теме (1, 2, 3, ...), "
            "которые частично повторяют друг друга, но содержат разные формулировки, даты и важные уточнения. "
            "Твоя задача — внимательно проанализировать ВСЕ исходные документы, учитывать различия между ними "
            "и формировать единую служебную записку, опираясь на совокупность информации, а не только на первый документ. "
            "Если в промте предусмотрен раздел \"Приложение\" и/или тебе передан явный список приложений, в конце записки ОБЯЗАТЕЛЬНО создай раздел \"Приложение\". "
            "В этом разделе перечисли: (1) все исходные документы из переданного списка приложений (сохранить их названия), "
            "(2) все нормативные правовые акты (законы, постановления, ГОСТ и т.п.), на которые ты ссылаешься в тексте, с полным наименованием, номером и датой. "
            "Не придумывай новые документы или НПА, которых нет во входных данных. "
            "Структура и оформление итоговой служебной записки должны соответствовать актуальному пользовательскому шаблону; "
            "если твои внутренние привычки подсказывают старую форму записки, игнорируй их и следуй только текущему промту и шаблону."
        )

        template_text = ""
        template_path = get_user_template_path()
        if template_path and os.path.isfile(template_path):
            try:
                with open(template_path, "rb") as f:
                    data = f.read()
                template_text = extract_docx_text(data) or ""
            except Exception as exc:  # pylint: disable=broad-except
                LOGGER.exception(
                    "Не удалось прочитать пользовательский шаблон служебной записки из %s: %s",
                    template_path,
                    exc,
                )

        parts: list[str] = []
        if template_text.strip():
            parts.extend(
                [
                    "=== ПОЛЬЗОВАТЕЛЬСКИЙ ШАБЛОН СЛУЖЕБНОЙ ЗАПИСКИ (из папки USER) ===",
                    template_text.strip(),
                    "",
                ]
            )

        parts.extend(
            [
                prompt_text.strip(),
                "",
                "Ниже приведены несколько связанных исходных документов по одной теме (1, 2, 3, ...).",
                "Документы могут быть похожи, но не идентичны; они дополняют или уточняют друг друга.",
                "При подготовке служебной записки учитывай все документы целиком и обращай внимание на различия между ними,",
                "в том числе на разные даты, формулировки, ответы органов и иные уточнения.",
                "",
            ]
        )

        for idx, text in enumerate(source_texts, start=1):
            if not text:
                continue
            parts.append(f"=== ИСХОДНЫЙ ТЕКСТ {idx} ===\n{text.strip()}")

        if appendix_info:
            parts.append("")
            parts.append("=== ПРИЛОЖЕНИЯ К ЗАПИСКЕ ===")
            parts.extend(item.strip() for item in appendix_info if item.strip())

        user_content = "\n".join(parts).strip()

        payload = {
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_content},
            ],
        }

        # Шаг выравнивания структуры уводим на второй Groq-аккаунт.
        body = await self._chat_completion_with_fallback(payload, api_key=self.secondary_api_key)
        choices = body.get("choices") or []
        if not choices:
            raise ValueError("Groq не вернул варианты ответа при генерации служебной записки по промту")

        content = choices[0]["message"]["content"]
        memo_text = content.strip()

        self._debug_log_interaction(
            title="Command1/2: initial memo draft",
            system_prompt=system_prompt,
            user_content=user_content,
            response_text=memo_text,
            skip_output=True,
        )

        return memo_text

    async def enforce_memo_structure(self, draft: str, prompt_text: str) -> str:
        """Переписать черновик служебной записки, строго выровняв структуру по промту."""

        system_prompt = (
            "Ты редактор служебных записок. У тебя есть подробный промт с требованиями к структуре "
            "и черновик записки, подготовленный ИИ. Твоя задача — переписать черновик так, чтобы он "
            "строго соответствовал структуре и требованиям промта, не добавляя новых фактов."
        )

        user_lines: list[str] = [
            "=== ПРОМПТ (ТРЕБОВАНИЯ К СТРУКТУРЕ) ===",
            prompt_text.strip(),
            "",
            "=== ЧЕРНОВИК СЛУЖЕБНОЙ ЗАПИСКИ ===",
            draft.strip(),
        ]

        user_content = "\n".join(user_lines)

        payload = {
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_content},
            ],
        }

        body = await self._chat_completion_with_fallback(payload)
        choices = body.get("choices") or []
        if not choices:
            raise ValueError("Groq не вернул варианты ответа при выравнивании структуры служебной записки")

        content = choices[0]["message"]["content"]
        fixed_text = content.strip()

        self._debug_log_interaction(
            title="Command1/2: structure enforcement",
            system_prompt=system_prompt,
            user_content=user_content,
            response_text=fixed_text,
            skip_output=True,
        )

        return fixed_text

    async def refine_memo_with_examples(self, draft: str, examples: list[str]) -> str:
        """Уточнить/переписать черновик служебной записки с опорой на образцы пользователя."""

        if not examples:
            return draft.strip()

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
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_content},
            ],
        }

        try:
            # Уточнение по образцам выполняем через основной ключ Groq.
            body = await self._chat_completion_with_fallback(payload)
        except httpx.HTTPError as exc:  # noqa: PERF203
            LOGGER.warning(
                "Пропускаю уточнение служебной записки по образцам из-за ошибки Groq (использую исходный черновик): %s",
                exc,
            )
            return draft.strip()

        choices = body.get("choices") or []
        if not choices:
            raise ValueError("Groq не вернул варианты ответа при уточнении служебной записки")

        content = choices[0]["message"]["content"]
        refined_text = content.strip()

        self._debug_log_interaction(
            title="Memo refinement with user examples",
            system_prompt=system_prompt,
            user_content=user_content,
            response_text=refined_text,
            skip_output=True,
        )

        return refined_text

    async def check_legal_quality(self, draft: str, mode: str, prompt_text: str) -> str:
        """Проверить юридическую корректность и оформление текста служебной записки."""

        url = f"{self.base_url}/chat/completions"
        model_name = self.legal_model or self.model
        mode_label = "простая" if mode == "simple" else "сложная"

        system_prompt = (
            "Ты опытный юрист и финальный редактор служебных записок. "
            "Твоя задача — проверить текст записки на юридическую корректность формулировок, ссылок на НПА, "
            "отсутствие внутренних противоречий и соответствие официально-деловому стилю. При необходимости "
            "ты можешь ЗНАЧИТЕЛЬНО переработать текст: улучшить структуру, логику изложения и качество формулировок, "
            "привести документ к образцовому уровню, но при этом не изменять фактическое содержание и не придумывать новые факты. "
            "Используй уже упомянутые во входных материалах нормативные правовые акты (законы, постановления, ГОСТ и т.п.) "
            "для усиления доказательной базы: в констатирующей части и выводах при необходимости добавляй ссылки на конкретные нормы "
            "и короткие цитаты с указанием реквизитов НПА, если это повышает убедительность и точность текста. Не добавляй новые НПА, "
            "которых нет во входных данных. Если черновик выглядит слабым, фрагментарным или противоречивым, перепиши его так, чтобы итоговый текст "
            "выглядел как работа сильной модели, строго соблюдал требования промта и действующее законодательство РФ. Все предложения и мероприятия, "
            "особенно в разделе 3.2, оформляй в сдержанной, нейтральной и рекомендательной форме (формулировки вроде 'целесообразно', "
            "'представляется обоснованным', 'следует рассмотреть вопрос о ...')."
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
                result_text = content.strip()

                # Явно помечаем, какая модель использовалась на шаге юридической проверки,
                # чтобы в заголовке debug-лога отображалась именно она (GPT120B), а не предыдущая 20B.
                try:
                    self.last_used_model = model_name
                except Exception:  # pylint: disable=broad-except
                    pass

                self._debug_log_interaction(
                    title=f"Command1/2: legal quality check (mode={mode})",
                    system_prompt=system_prompt,
                    user_content=user_content,
                    response_text=result_text,
                    skip_output=True,
                )

                return result_text
            except httpx.HTTPStatusError as exc:  # noqa: PERF203
                status_code = getattr(getattr(exc, "response", None), "status_code", None)
                if status_code == 429 and attempt < max_retries:
                    await asyncio.sleep(2 * (attempt + 1))
                    continue
                raise

    async def generate_report_from_memo(
        self,
        memo_text: str,
        extra_materials: Optional[str] = None,
    ) -> str:
        """Подготовить доклад по готовой служебной записке и, опционально, дополнительным материалам."""

        url = f"{self.base_url}/chat/completions"
        system_prompt = (
            "Ты эксперт по подготовке докладов для руководства на основе служебных записок. "
            "Соблюдай предоставленный промт, структуру и стиль доклада. "
            "Не придумывай фактов и источников, которых нет в исходных материалах. "
            "Структура и оформление итогового доклада должны соответствовать актуальному пользовательскому шаблону доклада; "
            "если твои внутренние привычки подсказывают старую форму доклада, игнорируй их и следуй только текущему промту и шаблону."
        )

        report_template_text = ""
        report_template_path = get_report_template_path()
        if report_template_path and os.path.isfile(report_template_path):
            try:
                with open(report_template_path, "rb") as f:
                    data = f.read()
                report_template_text = extract_docx_text(data) or ""
            except Exception as exc:  # pylint: disable=broad-except
                LOGGER.exception(
                    "Не удалось прочитать пользовательский шаблон доклада из %s: %s",
                    report_template_path,
                    exc,
                )

        cleaned_memo = (memo_text or "").strip()
        max_memo_chars = 12000
        if len(cleaned_memo) > max_memo_chars:
            LOGGER.warning(
                "Текст служебной записки для доклада обрезан с %s до %s символов для соблюдения лимита модели Groq",
                len(cleaned_memo),
                max_memo_chars,
            )
            cleaned_memo = cleaned_memo[:max_memo_chars]

        user_lines: list[str] = []
        if report_template_text.strip():
            user_lines.extend(
                [
                    "=== ПОЛЬЗОВАТЕЛЬСКИЙ ШАБЛОН ДОКЛАДА (из папки USER) ===",
                    report_template_text.strip(),
                    "",
                ]
            )

        user_lines.extend(
            [
                REPORT_PROMPT,
                "",
                "Ниже приведён текст служебной записки, на основе которой нужно подготовить доклад.",
                "=== СЛУЖЕБНАЯ ЗАПИСКА ===",
                cleaned_memo or "[Текст служебной записки отсутствует]",
                "",
            ]
        )

        if extra_materials:
            cleaned_extra = extra_materials.strip()
            if cleaned_extra:
                user_lines.extend(
                    [
                        "Ниже приведены дополнительные материалы (результаты поиска, аналитика и т.п.), которые можно использовать при подготовке доклада.",
                        "=== ДОПОЛНИТЕЛЬНЫЕ МАТЕРИАЛЫ ===",
                        cleaned_extra,
                        "",
                        "Если дополнительные материалы явно противоречат служебной записке, укажи это в выводах.",
                    ]
                )
        else:
            user_lines.append(
                "Дополнительные материалы для доклада не предоставлены. "
                "Не придумывай внешние источники и укажи в перечне источников, что использовалась только служебная записка.",
            )

        user_content = "\n".join(user_lines)

        payload = {
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_content},
            ],
        }

        body = await self._chat_completion_with_fallback(payload)
        choices = body.get("choices") or []
        if not choices:
            raise ValueError("Groq не вернул варианты ответа для доклада по служебной записке")

        content = choices[0]["message"]["content"]
        report_text = content.strip()

        self._debug_log_interaction(
            title="Command3: report generation from memo",
            system_prompt=system_prompt,
            user_content=user_content,
            response_text=report_text,
            skip_output=True,
        )

        return report_text

    async def generate_copilot2_document(
        self,
        base_text: str,
        promt2_text: str,
        copilot_text: str,
        extra_materials: Optional[str] = None,
    ) -> str:
        """Подготовить новый документ по сценарию Promt2 + Promp Capilot_2 на основе исходного текста."""

        url = f"{self.base_url}/chat/completions"
        model_name = "openai/gpt-oss-120b"

        system_prompt = (
            "Ты эксперт по подготовке аналитических докладов для руководства и служебных записок. "
            "У тебя есть подробный промт Promt2 с требованиями к структуре и содержанию, "
            "а также отдельный документ Promp Capilot_2 с дополнительными инструкциями по оформлению и подаче материала. "
            "Твоя задача — на основе исходного текста подготовить новый аналитический доклад для руководства, который "
            "одновременно соответствует требованиям Promt2 и указаниям Promp Capilot_2. Не добавляй фактов, явно не "
            "следующих из исходного текста, и не придумывай ссылки на документы или источники, которых нет в материалах."
        )

        cleaned_base = (base_text or "").strip()
        max_base_chars = 12000
        if len(cleaned_base) > max_base_chars:
            LOGGER.warning(
                "Исходный текст для сценария Copilot2 обрезан с %s до %s символов для соблюдения лимита модели Groq",
                len(cleaned_base),
                max_base_chars,
            )
            cleaned_base = cleaned_base[:max_base_chars]

        user_lines: list[str] = [
            "=== ПРОМПТ Promt2 (требования к документу) ===",
            (promt2_text or "").strip() or "[Текст Promt2 отсутствует]",
            "",
            "=== ДОКУМЕНТ Promp Capilot_2 (дополнительные инструкции) ===",
            (copilot_text or "").strip() or "[Текст Promp Capilot_2 отсутствует]",
            "",
            "=== ИСХОДНЫЙ ТЕКСТ ДЛЯ НОВОГО ДОКУМЕНТА ===",
            cleaned_base or "[Исходный текст отсутствует]",
        ]

        if extra_materials:
            cleaned_extra = extra_materials.strip()
            if cleaned_extra:
                user_lines.extend(
                    [
                        "",
                        "=== ДОПОЛНИТЕЛЬНЫЕ МАТЕРИАЛЫ (в т.ч. из веб-поиска) ===",
                        cleaned_extra,
                        "",
                        (
                            "Используй дополнительные материалы только для уточнения и дополнения анализа по теме доклада. "
                            "Темы веб-источников не являются отдельными самостоятельными разделами доклада и не должны "
                            "становиться его основной структурой. Не придумывай ссылки на документы и источники, которых нет "
                            "в исходных материалах, и не искажай факты, приведённые в служебной записке или докладе."
                        ),
                        "",
                        (
                            "Если среди дополнительных материалов есть блоки вида '=== ВЕБ-ИСТОЧНИК N ===', "
                            "в итоговом документе в разделе 'ПРИЛОЖЕНИЕ' после всех внутренних документов "
                            "добавь отдельные пункты для каждого такого веб-источника. Для каждого N сформируй "
                            "строку формата 'Веб-источник N: <краткое название> — <URL>', продолжая нумерацию "
                            "приложений по порядку (например: 9., 10., 11. и т.д.). Если URL в материале не указан, "
                            "в строке укажи только краткое название без URL. Не добавляй новые веб-источники или номера N, "
                            "которых нет среди переданных блоков '=== ВЕБ-ИСТОЧНИК N ==='."
                        ),
                        "",
                        (
                            "Когда ты используешь в основном тексте конкретный факт, вывод или формулировку, явно "
                            "опирающуюся на веб-источник N (из блоков '=== ВЕБ-ИСТОЧНИК N ==='), по возможности добавь "
                            "в конце соответствующего предложения краткую пометку в круглых скобках вида "
                            "'(по данным Веб-источника N)'. Не злоупотребляй: достаточно нескольких таких пометок "
                            "на весь документ, только там, где вклад веб-источника действительно существенный. "
                            "В одном из первых абзацев доклада (после описания основания и цели) добавь отдельное "
                            "краткое предложение вида 'При подготовке доклада использованы дополнительные материалы из "
                            "открытых веб-источников (веб-поиск)'."
                        ),
                    ]
                )

        user_lines.extend(
            [
                "",
                (
                    "Подготовь новый доклад на русском языке для руководства, который строго следует структуре и "
                    "требованиям из Promt2 и одновременно учитывает все релевантные указания из Promp Capilot_2. Документ "
                    "должен быть оформлен именно как доклад (а не как служебная записка), но при этом сохранять требуемую "
                    "структуру разделов. Верни только финальный текст нового доклада без комментариев и пояснений."
                ),
            ]
        )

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
                        "Groq не вернул варианты ответа при генерации документа по сценарию Copilot2"
                    )
                content = choices[0]["message"]["content"]
                result_text = content.strip()

                self._debug_log_interaction(
                    title="Command4: Copilot2 document generation",
                    system_prompt=system_prompt,
                    user_content=user_content,
                    response_text=result_text,
                )

                return result_text
            except httpx.HTTPStatusError as exc:  # noqa: PERF203
                status_code = getattr(getattr(exc, "response", None), "status_code", None)
                if status_code == 429 and attempt < max_retries:
                    await asyncio.sleep(2 * (attempt + 1))
                    continue
                raise


def load_settings() -> tuple[str, dict[str, str]]:
    # В Windows-файловой системе .env часто сохраняется в кодировке Windows-1251,
    # из-за чего python-dotenv под WSL (ожидает UTF-8) может падать с UnicodeDecodeError.
    # Явно укажем encoding="cp1251", чтобы корректно прочитать такой файл.
    load_dotenv(encoding="cp1251")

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


async def debug_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Запустить анализ инструкций для последнего запуска команды 1/2/3/4.

    Использование: /debug 1, /debug 2, /debug 3, /debug 4.
    """

    message = update.effective_message
    if not message:
        return

    if not context.args:
        await message.reply_text(
            "Использование: /debug N, где N — номер команды (1, 2, 3 или 4).\n"
            "Например: /debug 1 — анализ последнего запуска первой команды."
        )
        return

    raw_arg = (context.args[0] or "").strip()
    if raw_arg not in {"1", "2", "3", "4"}:
        await message.reply_text("Номер команды должен быть 1, 2, 3 или 4.")
        return

    cmd_number = int(raw_arg)
    cmd_key = f"cmd{cmd_number}"

    chat_client = context.application.bot_data.get("chat_client")
    if not chat_client or not hasattr(chat_client, "last_command_context"):
        await message.reply_text(
            "Анализ недоступен: backend чата не настроен или не поддерживает debug-контекст."
        )
        return

    ctx = chat_client.last_command_context.get(cmd_key)  # type: ignore[attr-defined]
    if not ctx:
        await message.reply_text(
            f"Не найден последний запуск Команды {cmd_number} для анализа. "
            "Сначала выполните соответствующую команду, затем повторите /debug."
        )
        return

    try:
        await chat_client._debug_log_instruction_analysis(  # type: ignore[attr-defined]
            title=ctx.get("title") or f"Command{cmd_number}: debug replay",
            system_prompt=ctx.get("system_prompt") or "",
            user_content=ctx.get("user_content") or "",
            response_text=ctx.get("response_text") or "",
            command_number=cmd_number,
        )
    except Exception as exc:  # pylint: disable=broad-except
        LOGGER.exception("Не удалось выполнить debug-анализ для Команды %s: %s", cmd_number, exc)
        await message.reply_text(
            "Произошла техническая ошибка при обращении к LLM для анализа. "
            "Подробности см. в логах приложения."
        )
        return

    await message.reply_text(
        f"Выполнен анализ последнего запуска Команды {cmd_number}. "
        "Результат добавлен в debug-файлы (если они настроены в .env)."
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

    user_folder = os.path.abspath(os.path.join(base_dir, "USER"))
    if os.path.isdir(user_folder):
        preferred_name = "«Шаблон Служебной записки».docx"
        preferred_path = os.path.join(user_folder, preferred_name)
        if os.path.isfile(preferred_path):
            return preferred_path

        for name in sorted(os.listdir(user_folder)):
            lower = name.lower()
            if not lower.endswith(".docx"):
                continue
            if "шаблон" in lower and "записк" in lower:
                path = os.path.join(user_folder, name)
                if os.path.isfile(path):
                    return path

        for name in sorted(os.listdir(user_folder)):
            if not name.lower().endswith(".docx"):
                continue
            path = os.path.join(user_folder, name)
            if os.path.isfile(path):
                return path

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


def get_report_template_path() -> Optional[str]:
    """Определить путь к DOCX-шаблону доклада, если он задан."""

    base_dir = os.path.dirname(os.path.abspath(__file__))

    env_path = (os.getenv("REPORT_TEMPLATE_PATH") or "").strip()
    if env_path:
        candidate = env_path
        if not os.path.isabs(candidate):
            candidate = os.path.abspath(os.path.join(base_dir, candidate))
        if os.path.isfile(candidate):
            return candidate

    user_folder = os.path.abspath(os.path.join(base_dir, "USER"))
    if os.path.isdir(user_folder):
        preferred_name = "«Шаблон доклада».docx"
        candidate = os.path.join(user_folder, preferred_name)
        if os.path.isfile(candidate):
            return candidate

        for name in sorted(os.listdir(user_folder)):
            lower = name.lower()
            if not lower.endswith(".docx"):
                continue
            if "шаблон" in lower and "доклад" in lower:
                path = os.path.join(user_folder, name)
                if os.path.isfile(path):
                    return path

    # Запасной вариант: стандартный файл "Доклад_шаблон.docx" в папке USER рядом с bot.py
    candidate = os.path.join(user_folder, "Доклад_шаблон.docx")
    if os.path.isfile(candidate):
        return candidate

    # Ещё один запасной вариант: старая папка USER на рабочем столе (два уровня выше)
    legacy_folder = os.path.abspath(os.path.join(base_dir, "..", "..", "USER"))
    if os.path.isdir(legacy_folder):
        legacy_candidate = os.path.join(legacy_folder, "«Шаблон доклада».docx")
        if os.path.isfile(legacy_candidate):
            return legacy_candidate

        legacy_candidate = os.path.join(legacy_folder, "USERДоклад_шаблон.docx")
        if os.path.isfile(legacy_candidate):
            return legacy_candidate

        legacy_candidate = os.path.join(legacy_folder, "Доклад_шаблон.docx")
        if os.path.isfile(legacy_candidate):
            return legacy_candidate

    return None


def report_docx_from_text_with_template(text: str) -> io.BytesIO:
    """Сформировать DOCX доклада, используя шаблон доклада, если он есть."""

    text = _convert_markdown_tables_to_text(text)
    template_path = get_report_template_path()
    if not template_path:
        return docx_bytes_from_text(text)

    try:
        document = DocxDocument(template_path)

        base_style = None
        base_alignment = None
        try:
            base_style = document.styles["Normal"]
            base_alignment = base_style.paragraph_format.alignment
        except KeyError:
            for para in document.paragraphs:
                if para.text and para.style is not None:
                    base_style = para.style
                    base_alignment = para.alignment
                    break

        for table in list(document.tables):
            tbl = table._element
            parent = tbl.getparent()
            if parent is not None:
                parent.remove(tbl)

        for para in list(document.paragraphs):
            p = para._element
            parent = p.getparent()
            if parent is not None:
                parent.remove(p)

        for line in text.splitlines():
            _add_formatted_paragraph(document, line, base_style, base_alignment)

        buffer = io.BytesIO()
        document.save(buffer)
        buffer.seek(0)
        return buffer
    except Exception as exc:  # pylint: disable=broad-except
        LOGGER.exception("Не удалось применить шаблон доклада: %s", exc)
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
    config = {
        "simple": ("SIMPLE_MEMO_REFERENCE_FILES", 1, 10),
        "complex": ("COMPLEX_MEMO_REFERENCE_FILES", 20, 29),
        "report_simple": ("REPORT_SIMPLE_REFERENCE_FILES", 30, 39),
        "report_complex": ("REPORT_COMPLEX_REFERENCE_FILES", 40, 49),
    }.get(mode)
    if not config:
        return []

    env_name, num_min, num_max = config

    base_dir = os.path.dirname(os.path.abspath(__file__))
    max_files_per_mode = 10

    paths: list[str] = []

    doc_dir = os.path.join(base_dir, "DOC")
    if os.path.isdir(doc_dir):
        doc_names = [
            name
            for name in os.listdir(doc_dir)
            if name.lower().endswith(".docx")
        ]

        doc_entries: list[tuple[int, str]] = []
        for name in doc_names:
            match = re.match(r"^(\d+)[\s._-]", name)
            if not match:
                continue
            try:
                number = int(match.group(1))
            except ValueError:
                continue
            if num_min <= number <= num_max:
                doc_entries.append((number, name))

        for _, name in sorted(doc_entries, key=lambda item: (item[0], item[1].lower())):
            full = os.path.join(doc_dir, name)
            if full not in paths:
                paths.append(full)
            if len(paths) >= max_files_per_mode:
                break

    if not paths:
        raw = (os.getenv(env_name) or "").strip()
        if raw:
            parts = [p.strip() for p in re.split(r"[;,]", raw) if p.strip()]
            for part in parts:
                path = part
                if not os.path.isabs(path):
                    path = os.path.join(base_dir, path)
                if not os.path.isfile(path) or path in paths:
                    continue
                basename = os.path.basename(path)
                match = re.match(r"^(\d+)[\s._-]", basename)
                if not match:
                    LOGGER.warning(
                        "Файл ссылочного документа %s из %s пропущен: отсутствует числовой префикс в имени",
                        path,
                        env_name,
                    )
                    continue
                try:
                    number = int(match.group(1))
                except ValueError:
                    LOGGER.warning(
                        "Файл ссылочного документа %s из %s пропущен: не удалось прочитать числовой префикс",
                        path,
                        env_name,
                    )
                    continue
                if not (num_min <= number <= num_max):
                    LOGGER.warning(
                        "Файл ссылочного документа %s из %s пропущен: ожидается числовой префикс в диапазоне %s–%s",
                        path,
                        env_name,
                        num_min,
                        num_max,
                    )
                    continue
                paths.append(path)
                if len(paths) >= max_files_per_mode:
                    break

    if paths:
        return paths[:max_files_per_mode]

    if mode == "simple":
        fallback = _auto_reference_paths_from_desktop("исходные документы для 3й команды(простой)")
        filtered: list[str] = []
        for full in fallback:
            if not os.path.isfile(full):
                continue
            basename = os.path.basename(full)
            match = re.match(r"^(\d+)[\s._-]", basename)
            if not match:
                LOGGER.warning(
                    "Файл ссылочного документа %s из резервной папки пропущен: отсутствует числовой префикс в имени",
                    full,
                )
                continue
            try:
                number = int(match.group(1))
            except ValueError:
                LOGGER.warning(
                    "Файл ссылочного документа %s из резервной папки пропущен: не удалось прочитать числовой префикс",
                    full,
                )
                continue
            if not (num_min <= number <= num_max):
                LOGGER.warning(
                    "Файл ссылочного документа %s из резервной папки пропущен: ожидается числовой префикс в диапазоне %s–%s",
                    full,
                    num_min,
                    num_max,
                )
                continue
            filtered.append(full)
            if len(filtered) >= max_files_per_mode:
                break
        if filtered:
            return filtered
    return []


def build_reference_appendix_list_for_mode(mode: str) -> list[str]:
    paths = _get_reference_paths_for_mode(mode)
    lines: list[str] = []
    for idx, path in enumerate(paths, start=1):
        name = os.path.basename(path) if path else ""
        if not name:
            continue
        lines.append(f"{idx}) {name}")
    return lines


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
            # Игнорируем временные/lock-файлы Word вида ~$*.docx
            base_name = os.path.basename(path)
            if base_name.startswith("~$"):
                continue
            paths.append(path)
    else:
        base_dir = os.path.dirname(os.path.abspath(__file__))
        candidate_folders = [
            os.path.abspath(os.path.join(base_dir, "USER")),
            os.path.abspath(os.path.join(base_dir, "..", "..", "USER")),
        ]
        for folder in candidate_folders:
            if not os.path.isdir(folder):
                continue
            for name in sorted(os.listdir(folder)):
                # Игнорируем временные/lock-файлы Word
                if name.startswith("~$"):
                    continue
                lower = name.lower()
                if not lower.endswith(".docx"):
                    continue
                if "доклад" in lower:
                    continue
                paths.append(os.path.join(folder, name))
                if len(paths) >= max_files:
                    break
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


def load_report_extra_materials(mode: Optional[str] = None, max_files: int = 5) -> str:
    """Загрузить тексты дополнительных материалов (в т.ч. интернет-источников) для доклада.

    Источники берутся в следующем порядке:
    1) Переменная окружения REPORT_EXTRA_FILES — список путей к DOCX через ';' или ','.
    2) Папка USER рядом с bot.py (для новой структуры проекта).
    3) Старая папка USER на один уровень выше рабочего стола (совместимость).
    """
    base_dir = os.path.dirname(os.path.abspath(__file__))

    doc_paths: list[str] = []
    if mode:
        doc_paths = _get_reference_paths_for_mode(mode)

    raw = (os.getenv("REPORT_EXTRA_FILES") or "").strip()
    extra_paths: list[str] = []

    if raw:
        parts = [p.strip() for p in re.split(r"[;,]", raw) if p.strip()]
        for part in parts[:max_files]:
            path = part
            if not os.path.isabs(path):
                candidate = os.path.abspath(os.path.join(base_dir, path))
                if os.path.isfile(candidate):
                    path = candidate
            extra_paths.append(path)
    else:
        user_folder = os.path.abspath(os.path.join(base_dir, "USER"))
        if os.path.isdir(user_folder):
            for name in sorted(os.listdir(user_folder)):
                if not name.lower().endswith(".docx"):
                    continue
                if "шаблон" in name.lower():
                    continue
                extra_paths.append(os.path.join(user_folder, name))
                if len(extra_paths) >= max_files:
                    break

        if not extra_paths:
            legacy_folder = os.path.abspath(os.path.join(base_dir, "..", "..", "USER"))
            if os.path.isdir(legacy_folder):
                for name in sorted(os.listdir(legacy_folder)):
                    if not name.lower().endswith(".docx"):
                        continue
                    if "шаблон" in name.lower():
                        continue
                    extra_paths.append(os.path.join(legacy_folder, name))
                    if len(extra_paths) >= max_files:
                        break

    all_paths: list[str] = []
    for path in doc_paths + extra_paths:
        if path not in all_paths:
            all_paths.append(path)

    materials: list[str] = []
    for idx, path in enumerate(all_paths, start=1):
        if not os.path.isfile(path):
            LOGGER.warning("Файл дополнительного материала для доклада не найден: %s", path)
            continue
        try:
            with open(path, "rb") as f:
                data = f.read()
            text = extract_docx_text(data)
            if text:
                header = f"=== ДОПОЛНИТЕЛЬНЫЙ ИСТОЧНИК {idx}: {os.path.basename(path)} ==="
                materials.append(f"{header}\n{text.strip()}")
        except Exception as exc:  # pylint: disable=broad-except
            LOGGER.exception("Не удалось прочитать дополнительный материал для доклада %s: %s", path, exc)

    if not materials:
        return ""

    combined = "\n\n".join(materials).strip()

    max_extra_chars = 8000
    if len(combined) > max_extra_chars:
        LOGGER.warning(
            "Текст дополнительных материалов для доклада обрезан с %s до %s символов для соблюдения лимита модели Groq",
            len(combined),
            max_extra_chars,
        )
        combined = combined[:max_extra_chars]

    return combined


async def _fetch_bing_rss_materials(query: str, max_results: int = 5) -> tuple[str, int]:
    """Резервный путь: получить результаты поиска Bing через RSS-ленту.

    Используется, когда Playwright не смог вытащить ни одного результата
    из основной HTML-страницы выдачи.
    """

    rss_url = (
        "https://www.bing.com/search?q="
        + urllib.parse.quote(query)
        + "&setlang=ru&format=rss"
    )

    try:
        async with httpx.AsyncClient(timeout=30.0) as client:
            response = await client.get(
                rss_url,
                headers={
                    "User-Agent": "Mozilla/5.0 (compatible; TelegramBotPlaywright/1.0)",
                },
            )
        response.raise_for_status()
    except httpx.HTTPError as exc:  # pylint: disable=broad-except
        LOGGER.exception("Не удалось выполнить RSS-поиск Bing: %s", exc)
        return "", 0

    try:
        root = ET.fromstring(response.text)
    except Exception as exc:  # pylint: disable=broad-except
        LOGGER.exception("Не удалось распарсить RSS Bing: %s", exc)
        return "", 0

    items = root.findall(".//item")
    if not items:
        return "", 0

    snippets: list[str] = []
    for item in items:
        if len(snippets) >= max_results:
            break

        title = (item.findtext("title") or "").strip()
        desc = (item.findtext("description") or "").strip()
        link = (item.findtext("link") or "").strip()

        if not (title or desc):
            continue

        combined_text = f"{title} {desc}".strip()
        host = ""
        if link:
            try:
                host = urllib.parse.urlparse(link).hostname or ""
            except Exception:  # pylint: disable=broad-except
                host = ""

        # Отбрасываем заведомо нерелевантные иностранные домены
        blocked_domains = ("baidu.com", "zhihu.com", "bilibili.com", "qq.com")
        if host and any(bad in host for bad in blocked_domains):
            continue

        # Если в заголовке/описании нет кириллицы, допускаем такой источник
        # только для очевидно русскоязычных доменов (.ru, .su, .рф, .gov.ru).
        if combined_text and not _contains_cyrillic(combined_text):
            if not host.endswith((".ru", ".su", ".рф")) and not host.endswith(".gov.ru"):
                continue

        block_index = len(snippets) + 1
        lines: list[str] = [f"=== ВЕБ-ИСТОЧНИК {block_index} ==="]
        if title:
            lines.append(title)
        if desc:
            lines.append(desc)
        if link:
            lines.append(f"URL: {link}")
        snippets.append("\n".join(lines).strip())

    if not snippets:
        return "", 0

    combined = "\n\n".join(snippets).strip()

    max_chars = 4000
    if len(combined) > max_chars:
        LOGGER.warning(
            "Текст результатов RSS-поиска Bing обрезан с %s до %s символов",
            len(combined),
            max_chars,
        )
        combined = combined[:max_chars]

    return combined, len(snippets)


async def fetch_web_search_materials(query: str, max_results: int = 5) -> tuple[str, int]:
    query = (query or "").strip()
    if not query:
        return "", 0

    snippets: list[str] = []

    try:
        async with async_playwright() as p:
            browser = await p.chromium.launch(headless=True)
            page = await browser.new_page()

            search_url = (
                "https://www.bing.com/search?q="
                + urllib.parse.quote(query)
                + "&setlang=ru"
            )

            await page.goto(search_url, wait_until="domcontentloaded", timeout=45000)
            await page.wait_for_timeout(3000)

            # Лёгкий диагностический вывод: только URL и заголовок страницы поиска.
            try:
                debug_title = await page.title()
                debug_url = page.url
                print("DEBUG_PLAYWRIGHT_URL:", debug_url)
                print("DEBUG_PLAYWRIGHT_TITLE:", debug_title)
            except Exception as debug_exc:  # pylint: disable=broad-except
                print("DEBUG_PLAYWRIGHT_META_ERROR:", debug_exc)

            # Основной селектор результатов Bing
            results = page.locator("li.b_algo")
            count = await results.count()

            # Запасной – общий список результатов
            if count == 0:
                results = page.locator("#b_results li")
                count = await results.count()

            if count == 0:
                results = page.locator("main li")
                count = await results.count()

            for idx in range(min(count, max_results)):
                item = results.nth(idx)

                title = ""
                snippet = ""
                link = ""

                try:
                    title_loc = item.locator("h2")
                    if await title_loc.count():
                        title = (await title_loc.first.inner_text()).strip()
                except Exception:  # pylint: disable=broad-except
                    title = ""

                try:
                    snippet_loc = item.locator("p")
                    if await snippet_loc.count():
                        snippet = (await snippet_loc.first.inner_text()).strip()
                except Exception:  # pylint: disable=broad-except
                    snippet = ""

                try:
                    link_loc = item.locator("a")
                    if await link_loc.count():
                        href = await link_loc.first.get_attribute("href")
                        if href:
                            link = href.strip()
                except Exception:  # pylint: disable=broad-except
                    link = ""

                if not (title or snippet):
                    continue

                combined_text = f"{title} {snippet}".strip()
                host = ""
                if link:
                    try:
                        host = urllib.parse.urlparse(link).hostname or ""
                    except Exception:  # pylint: disable=broad-except
                        host = ""

                # Отбрасываем заведомо нерелевантные иностранные домены
                blocked_domains = ("baidu.com", "zhihu.com", "bilibili.com", "qq.com")
                if host and any(bad in host for bad in blocked_domains):
                    continue

                # Если в заголовке/описании нет кириллицы, допускаем такой источник
                # только для очевидно русскоязычных доменов (.ru, .su, .рф, .gov.ru).
                if combined_text and not _contains_cyrillic(combined_text):
                    if not host.endswith((".ru", ".su", ".рф")) and not host.endswith(".gov.ru"):
                        continue

                block_index = len(snippets) + 1
                lines: list[str] = [f"=== ВЕБ-ИСТОЧНИК {block_index} ==="]
                if title:
                    lines.append(title)
                if snippet:
                    lines.append(snippet)
                if link:
                    lines.append(f"URL: {link}")
                snippets.append("\n".join(lines).strip())

            await browser.close()
    except Exception as exc:  # pylint: disable=broad-except
        LOGGER.exception("Не удалось выполнить веб-поиск через Playwright для команды 4: %s", exc)
        return "", 0

    if not snippets:
        # Playwright не нашёл ни одного результата — пробуем резервный путь через RSS Bing.
        rss_text, rss_count = await _fetch_bing_rss_materials(query, max_results=max_results)
        if rss_text and rss_count:
            return rss_text, rss_count
        return "", 0

    combined = "\n\n".join(snippets).strip()

    max_chars = 4000
    if len(combined) > max_chars:
        LOGGER.warning(
            "Текст результатов веб-поиска для команды 4 (Playwright) обрезан с %s до %s символов",
            len(combined),
            max_chars,
        )
        combined = combined[:max_chars]

    return combined, len(snippets)


def text_contains_any(text: str, fragments: tuple[str, ...]) -> bool:
    """Проверить, что хотя бы один фрагмент встречается в тексте."""

    return any(fragment in text for fragment in fragments)


def text_contains_all(text: str, fragments: tuple[str, ...]) -> bool:
    """Проверить, что все указанные фрагменты встречаются в тексте."""

    return all(fragment in text for fragment in fragments)


def _contains_cyrillic(text: str) -> bool:
    """Проверить, что в тексте есть хотя бы один символ кириллицы.

    Используется для отбраковки заведомо нерелевантных веб-результатов
    (иностранные сайты без русского текста, вроде Baidu/Zhihu).
    """

    for ch in text:
        code = ord(ch)
        if 0x0400 <= code <= 0x04FF or 0x0500 <= code <= 0x052F:
            return True
    return False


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

    # Сбрасываем счётчики токенов перед запуском основной логики команды 1.
    chat_client.reset_usage_counters()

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
    context.user_data["last_memo_text"] = memo_text

    doc_buffer = memo_docx_from_text_with_user_template(memo_text)
    output_name = os.path.splitext(file_name)[0] + "_simple_ready.docx"
    await message.reply_document(
        document=InputFile(doc_buffer, filename=output_name),
        caption="Готовая простая служебная записка",
    )

    # Уведомляем пользователя, если во время генерации приходилось
    # переключаться между моделями Groq (лимит, списанная модель и т.п.).
    for warning in chat_client.consume_model_warnings():
        await message.reply_text(warning)

    # Сообщаем пользователю расход токенов для Команды 1 (режим базы DOC).
    try:
        usage = chat_client.get_usage_counters()
        total = usage.get("total_tokens", 0)
        prompt = usage.get("prompt_tokens", 0)
        completion = usage.get("completion_tokens", 0)
        await message.reply_text(
            f"Команда 1 (база DOC): израсходовано токенов Groq — всего: {total}, промт: {prompt}, ответ: {completion}."
        )
    except Exception:  # pylint: disable=broad-except
        LOGGER.exception("Не удалось отправить информацию об использовании токенов для Команды 1 (база DOC)")

    # Сообщаем пользователю, сколько токенов израсходовано на выполнение Команды 1.
    try:
        usage = chat_client.get_usage_counters()
        total = usage.get("total_tokens", 0)
        prompt = usage.get("prompt_tokens", 0)
        completion = usage.get("completion_tokens", 0)
        await message.reply_text(
            f"Команда 1: израсходовано токенов Groq — всего: {total}, промт: {prompt}, ответ: {completion}."
        )
    except Exception:  # pylint: disable=broad-except
        LOGGER.exception("Не удалось отправить информацию об использовании токенов для Команды 1")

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

    # Сбрасываем счётчики токенов перед запуском основной логики команды 2.
    chat_client.reset_usage_counters()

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

    for warning in chat_client.consume_model_warnings():
        await message.reply_text(warning)

    # Сообщаем пользователю, сколько токенов израсходовано на выполнение Команды 2.
    try:
        usage = chat_client.get_usage_counters()
        total = usage.get("total_tokens", 0)
        prompt = usage.get("prompt_tokens", 0)
        completion = usage.get("completion_tokens", 0)
        await message.reply_text(
            f"Команда 2: израсходовано токенов Groq — всего: {total}, промт: {prompt}, ответ: {completion}."
        )
    except Exception:  # pylint: disable=broad-except
        LOGGER.exception("Не удалось отправить информацию об использовании токенов для Команды 2")

    return True


async def process_simple_db_memo(message, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Сформировать простую служебную записку только по базе ссылочных DOCX-документов."""

    chat_client: Optional[GroqChatClient] = context.application.bot_data.get("chat_client")
    if not chat_client:
        await message.reply_text(
            "Генерация служебной записки недоступна (chat backend не настроен). Попробуйте позже."
        )
        return

    # Сбрасываем счётчики токенов перед запуском Команды 1 (режим базы DOC).
    chat_client.reset_usage_counters()

    reference_texts = load_reference_texts_for_mode("simple")
    if not reference_texts:
        await message.reply_text(
            "Не найдены исходные DOCX-документы для простой записки с номерами 1–10 в папке DOC "
            "или в списке SIMPLE_MEMO_REFERENCE_FILES. Проверьте нумерацию файлов и повторите попытку."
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

    context.user_data["last_memo_text"] = memo_text

    doc_buffer = memo_docx_from_text_with_user_template(memo_text)
    output_name = "simple_memo_from_db.docx"
    await message.reply_document(
        document=InputFile(doc_buffer, filename=output_name),
        caption="Готовая простая служебная записка по базе документов",
    )

    for warning in chat_client.consume_model_warnings():
        await message.reply_text(warning)


async def process_complex_db_memo(message, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Сформировать сложную служебную записку по базе ссылочных DOCX-документов."""

    chat_client: Optional[GroqChatClient] = context.application.bot_data.get("chat_client")
    if not chat_client:
        await message.reply_text(
            "Генерация служебной записки недоступна (chat backend не настроен). Попробуйте позже."
        )
        return

    # Сбрасываем счётчики токенов перед запуском Команды 2 (режим базы DOC).
    chat_client.reset_usage_counters()

    reference_texts = load_reference_texts_for_mode("complex")
    if not reference_texts:
        await message.reply_text(
            "Не найдены исходные DOCX-документы для сложной записки с номерами 20–29 в папке DOC "
            "или в списке COMPLEX_MEMO_REFERENCE_FILES. Документы диапазона 1–10, уже использованные для простой записки, "
            "повторно не используются. Проверьте нумерацию файлов и повторите попытку."
        )
        return

    await message.reply_text(
        "Формирую сложную служебную записку по базе исходных документов, подождите..."
    )

    appendix_info = build_reference_appendix_list_for_mode("complex")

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

    context.user_data["last_memo_text"] = memo_text

    doc_buffer = memo_docx_from_text_with_user_template(memo_text)
    output_name = "complex_memo_from_db.docx"
    await message.reply_document(
        document=InputFile(doc_buffer, filename=output_name),
        caption="Готовая сложная служебная записка по базе документов",
    )

    for warning in chat_client.consume_model_warnings():
        await message.reply_text(warning)

    # Сообщаем пользователю расход токенов для Команды 2 (режим базы DOC).
    try:
        usage = chat_client.get_usage_counters()
        total = usage.get("total_tokens", 0)
        prompt = usage.get("prompt_tokens", 0)
        completion = usage.get("completion_tokens", 0)
        await message.reply_text(
            f"Команда 2 (база DOC): израсходовано токенов Groq — всего: {total}, промт: {prompt}, ответ: {completion}."
        )
    except Exception:  # pylint: disable=broad-except
        LOGGER.exception("Не удалось отправить информацию об использовании токенов для Команды 2 (база DOC)")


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


async def process_report_from_last_memo(message, context: ContextTypes.DEFAULT_TYPE) -> None:
    chat_client: Optional[GroqChatClient] = context.application.bot_data.get("chat_client")
    if not chat_client:
        await message.reply_text(
            "Генерация доклада недоступна (chat backend не настроен). Попробуйте позже."
        )
        return

    # Сбрасываем счётчики токенов перед запуском Команды 3.
    chat_client.reset_usage_counters()

    last_memo = (context.user_data.get("last_memo_text") or "").strip()
    if not last_memo:
        await message.reply_text(
            "В этом чате ещё не формировалась служебная записка. "
            "Сначала выполните первую или вторую команду для подготовки записки, затем повторите команду доклада."
        )
        return

    # Для доклада по последней служебной записке используем дополнительные материалы
    # из диапазона документов 30–39 (режим "report_simple") и, при наличии,
    # пользовательские файлы/источники.
    extra_materials = load_report_extra_materials(mode="report_simple")

    if extra_materials:
        await message.reply_text(
            "Формирую доклад по последней служебной записке с учётом дополнительных материалов, подождите..."
        )
    else:
        await message.reply_text("Формирую доклад по последней служебной записке, подождите...")

    report_text = await chat_client.generate_report_from_memo(
        memo_text=last_memo,
        extra_materials=extra_materials or None,
    )

    # Сохраняем последний доклад для использования в четвёртой команде.
    context.user_data["last_report_text"] = report_text

    doc_buffer = report_docx_from_text_with_template(report_text)
    output_name = "report_from_memo.docx"
    await message.reply_document(
        document=InputFile(doc_buffer, filename=output_name),
        caption="Готовый доклад по последней служебной записке",
    )

    for warning in chat_client.consume_model_warnings():
        await message.reply_text(warning)

    # Сообщаем пользователю расход токенов для Команды 3.
    try:
        usage = chat_client.get_usage_counters()
        total = usage.get("total_tokens", 0)
        prompt = usage.get("prompt_tokens", 0)
        completion = usage.get("completion_tokens", 0)
        await message.reply_text(
            f"Команда 3: израсходовано токенов Groq — всего: {total}, промт: {prompt}, ответ: {completion}."
        )
    except Exception:  # pylint: disable=broad-except
        LOGGER.exception("Не удалось отправить информацию об использовании токенов для Команды 3")


async def process_copilot2_from_last_memo(message, context: ContextTypes.DEFAULT_TYPE) -> None:
    chat_client: Optional[GroqChatClient] = context.application.bot_data.get("chat_client")
    if not chat_client:
        await message.reply_text(
            "Генерация документов по сценарию Promp Capilot_2 недоступна (chat backend не настроен). Попробуйте позже."
        )
        return

    # Сбрасываем счётчики токенов перед запуском Команды 4.
    chat_client.reset_usage_counters()

    last_report = (context.user_data.get("last_report_text") or "").strip()
    if not last_report:
        await message.reply_text(
            "В этом чате ещё не формировался доклад. "
            "Сначала выполните третью команду для подготовки доклада по служебной записке, затем повторите команду 4."
        )
        return

    base_dir = os.path.dirname(os.path.abspath(__file__))
    promt_dir = os.path.join(base_dir, "Promt")

    # Ищем актуальный Promt2 по новой схеме (Promt2.d_n), при отсутствии — используем Promt2.docx.
    promt2_path = _find_latest_promt_file("Promt2.d")
    if not promt2_path:
        candidate = os.path.join(promt_dir, "Promt2.docx")
        if os.path.isfile(candidate):
            promt2_path = candidate

    if not promt2_path or not os.path.isfile(promt2_path):
        await message.reply_text(
            "Не найден файл Promt2 для команды 4. Поместите файл Promt2.d_n.docx или Promt2.docx в папку Promt рядом с bot.py."
        )
        return

    try:
        with open(promt2_path, "rb") as f:
            promt2_bytes = f.read()
        promt2_text = extract_docx_text(promt2_bytes)
    except Exception as exc:  # pylint: disable=broad-except
        LOGGER.exception("Не удалось прочитать Promt2 для сценария Copilot2: %s", exc)
        await message.reply_text(
            "Не удалось прочитать файл Promt2 для команды 4. Проверьте файл и повторите попытку."
        )
        return

    copilot_path = os.path.join(promt_dir, "Promp Capilot_2.docx")
    if not os.path.isfile(copilot_path):
        await message.reply_text(
            "Не найден файл 'Promp Capilot_2.docx' в папке Promt. Поместите этот файл в папку Promt рядом с bot.py."
        )
        return

    try:
        with open(copilot_path, "rb") as f:
            copilot_bytes = f.read()
        copilot_text = extract_docx_text(copilot_bytes)
    except Exception as exc:  # pylint: disable=broad-except
        LOGGER.exception("Не удалось прочитать Promp Capilot_2 для сценария Copilot2: %s", exc)
        await message.reply_text(
            "Не удалось прочитать файл Promp Capilot_2.docx для команды 4. Проверьте файл и повторите попытку."
        )
        return

    # Формируем поисковый запрос для веб-поиска не из первой строки целиком,
    # а из строки с темой доклада (начинается с "Тема:"), чтобы результаты были более релевантны.
    web_query = ""
    if last_report.strip():
        lines = [line.strip() for line in last_report.split("\n") if line.strip()]

        # Ищем строку с темой доклада
        for line in lines:
            lower = line.lower()
            if lower.startswith("тема:") or lower.startswith("тема "):
                # Обрезаем служебное слово "Тема" и двоеточие, если есть
                cleaned = line
                for prefix in ("Тема:", "ТЕМА:", "тема:", "Тема", "ТЕМА", "тема"):
                    if cleaned.startswith(prefix):
                        cleaned = cleaned[len(prefix) :].strip(" :\t-")
                        break
                web_query = cleaned or line
                break

        # Если тему не нашли, используем первую непустую строку
        if not web_query and lines:
            web_query = lines[0]

    web_query = web_query[:200]

    await message.reply_text(
        "Формирую новый документ по сценарию Promp Capilot_2 на основе последнего доклада с использованием дополнительных материалов и веб-поиска (если доступен), подождите..."
    )

    web_materials = ""
    web_source_count = 0
    if web_query:
        web_materials, web_source_count = await fetch_web_search_materials(web_query)

    # Для сценария сложного доклада (Команда 4) используем дополнительные документы
    # из диапазона 40–49 (режим "report_complex") и, при наличии, пользовательские
    # файлы/источники из USER/REPORT_EXTRA_FILES.
    extra_files = load_report_extra_materials(mode="report_complex")

    extra_parts: list[str] = []
    if extra_files:
        extra_parts.append(extra_files)
    if web_materials:
        extra_parts.append(web_materials)

    combined_extra = "\n\n".join(extra_parts) if extra_parts else ""

    # Индикатор использования веб-поиска для пользователя.
    if web_source_count > 0:
        await message.reply_text(
            f"Веб-поиск через Playwright использован: найдено {web_source_count} источников."
        )
    elif web_query:
        await message.reply_text(
            "Веб-поиск через Playwright попытался выполниться, но подходящие результаты не найдены или произошла ошибка."
        )

    result_text = await chat_client.generate_copilot2_document(
        base_text=last_report,
        promt2_text=promt2_text,
        copilot_text=copilot_text,
        extra_materials=combined_extra or None,
    )

    doc_buffer = report_docx_from_text_with_template(result_text)
    output_name = "copilot2_from_memo.docx"
    await message.reply_document(
        document=InputFile(doc_buffer, filename=output_name),
        caption="Готовый документ по сценарию Promp Capilot_2",
    )

    for warning in chat_client.consume_model_warnings():
        await message.reply_text(warning)

    # Сообщаем пользователю расход токенов для Команды 4.
    try:
        usage = chat_client.get_usage_counters()
        total = usage.get("total_tokens", 0)
        prompt = usage.get("prompt_tokens", 0)
        completion = usage.get("completion_tokens", 0)
        await message.reply_text(
            f"Команда 4: израсходовано токенов Groq — всего: {total}, промт: {prompt}, ответ: {completion}."
        )
    except Exception:  # pylint: disable=broad-except
        LOGGER.exception("Не удалось отправить информацию об использовании токенов для Команды 4")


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
        # Ключевая фраза: «выполни простую записку по базе документов» (и близкие варианты).
        simple_db_processing = text_contains_all(
            normalized_text, ("выполн", "прост", "запис", "баз", "документ")
        )

        if simple_db_processing:
            await process_simple_db_memo(message=message, context=context)
            return

        # 2) Команда подготовки доклада по последней служебной записке ("третья команда" / запрос доклада).
        report_keywords = ("доклад", "докладу", "докладик", "долож", "отчет", "отчёт")
        third_command = text_contains_all(normalized_text, ("трет", "команд"))
        report_request = third_command or text_contains_any(normalized_text, report_keywords)

        if report_request:
            await process_report_from_last_memo(message=message, context=context)
            return

        # 3) Голосовые «команда 1/2/4» → запуск соответствующих сценариев по базе документов.
        # Дополнительно учитываем ситуацию, когда пользователь сказал "команда"
        # в предыдущем сообщении, а затем отдельно "первое" / "второе" / "четвёртое",
        # а также короткие сообщения вида "первый" / "второе" / "четвёртый" без слова "команда".
        has_first_marker = text_contains_any(normalized_text, ("перв", "1", "один"))
        has_second_marker = text_contains_any(normalized_text, ("втор", "2", "два"))
        has_fourth_marker = text_contains_any(normalized_text, ("четв", "4", "четыр"))

        first_command = (has_command_word and has_first_marker) or (pending_prefix and has_first_marker)
        second_command = (has_command_word and has_second_marker) or (pending_prefix and has_second_marker)
        fourth_command = (has_command_word and has_fourth_marker) or (pending_prefix and has_fourth_marker)

        # Короткие одно-два слова "первый" / "первое", "второй" / "второе" или
        # "четвёртый" / "четвёртое" считаем командами сами по себе, чтобы не
        # требовать обязательного слова "команда".
        token_count = len(normalized_text.split())
        if not first_command and has_first_marker and token_count <= 3:
            first_command = True
        if not second_command and has_second_marker and token_count <= 3:
            second_command = True
        if not fourth_command and has_fourth_marker and token_count <= 3:
            fourth_command = True

        # Обновляем флаг ожидаемой команды: если сейчас прозвучало только слово
        # "команда" без номера, запомним его. После срабатывания конкретной
        # команды флаг сбрасываем.
        if has_command_word and not (has_first_marker or has_second_marker or has_fourth_marker):
            context.user_data["pending_voice_command_prefix"] = True
        elif first_command or second_command or fourth_command:
            context.user_data.pop("pending_voice_command_prefix", None)

        if first_command:
            await process_simple_db_memo(message=message, context=context)
            return

        if second_command:
            await process_complex_db_memo(message=message, context=context)
            return

        if fourth_command:
            await process_copilot2_from_last_memo(message=message, context=context)
            return

        # 4) Команды выдачи шаблонов (выдай/подготовь простую/сложную записку)
        if matches_template_request(normalized_text, ("прост", "простая", "простую")):
            await send_memo_template(message, "simple")
            return
        if matches_template_request(normalized_text, ("слож", "сложная", "сложную")):
            await send_memo_template(message, "complex")
            return

        # 5) Команды подготовки простой/сложной записки по документам из заранее подготовленной папки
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

            context.user_data["last_memo_text"] = memo_text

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

    # Chat-клиент для генерации служебных записок (использует основной GROQ_API_KEY
    # и, при наличии, дополнительный GROQ_API_KEY_SECONDARY для части шагов,
    # чтобы распределять минутные лимиты по двум аккаунтам Groq).
    chat_client: Optional[GroqChatClient] = None
    groq_api_key = os.getenv("GROQ_API_KEY")
    if groq_api_key:
        groq_base_url = os.getenv("GROQ_BASE_URL", "https://api.groq.com/openai/v1").rstrip("/")
        chat_model = os.getenv("GROQ_CHAT_MODEL", "llama-3.3-70b-versatile")
        legal_model = os.getenv("GROQ_LEGAL_MODEL") or None

        # Второй ключ Groq для распределения нагрузки (необязательный).
        groq_api_key_secondary = os.getenv("GROQ_API_KEY_SECONDARY") or None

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
            secondary_api_key=groq_api_key_secondary,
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
    application.add_handler(CommandHandler("debug", debug_command))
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
