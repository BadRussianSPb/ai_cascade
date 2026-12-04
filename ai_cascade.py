r"""
================================================================================
МОДУЛЬ КАСКАДНОГО РАСПОЗНАВАНИЯ ДОКУМЕНТОВ ЧЕРЕЗ ИИ (ai_cascade.py)
================================================================================

НАЗНАЧЕНИЕ:
Единый модуль для работы с нейросетями (через ProxyAPI или любой OpenAI-совместимый API)
с автоматическим переключением на резервную модель при сбое основной (каскад).

ЧТО УМЕЕТ:
1. Принимает на вход либо готовый текст, либо путь к файлу любого популярного формата:
   - PDF (сначала вытаскивает текстовый слой; если это скан — рендерит 1-ю страницу
     в сжатый JPEG и автоматически разворачивает на 90°, если лист отсканирован боком).
   - Изображения (.jpg, .jpeg, .png, .webp).
   - Excel (.xlsx и старый формат 1С .xls).
   - Word (.docx и старый формат .doc через MS Word или встроенный парсер).
   - Текстовые файлы и выгрузки (.txt, .csv, .json, .xml).
2. Поддерживает разные API-ключи:
   - Можно передать один ключ на весь проект.
   - Можно задать отдельный ключ и свой URL для каждой модели в цепочке.
3. Автоматически отключает внутренние рассуждения (thinking) для моделей Anthropic,
   чтобы они не тратили токены и не возвращали пустой ответ.
4. Очищает ответ нейросети от markdown-оберток (```json) и возвращает готовый словарь dict.

КАК ПОДКЛЮЧИТЬ В ДРУГОМ ПРОЕКТЕ (ПРИМЕР):
    import sys
    sys.path.append(r"C:\Users\user\Documents\ai_core")  # Папка, где лежит этот файл
    from ai_cascade import AICascadeClient

    # Вариант 1: Свой ключ на проект, модели по умолчанию (Haiku 5.5 -> Gemini 3.5)
    ai = AICascadeClient(api_key="sk-ваш-ключ-проекта")

    # Вариант 2: Разные ключи для основной и резервной моделей
    ai = AICascadeClient(models=[
        {"model": "anthropic/claude-haiku-5-5", "api_key": "sk-ключ-1"},
        {"model": "google/gemini-3.5-flash-lite", "api_key": "sk-ключ-2"},
    ])

    # Вызов для файла (вернет dict):
    result = ai.ask_json(
        system_prompt="Твоя инструкция для ИИ...",
        file_path=r"C:\путь\к\документу.pdf",
        user_hint="Определи покупателя и дату",
        fallback_result={"company": "НЕ_ОПРЕДЕЛЕНО"}
    )
================================================================================
"""

import os
import re
import json
import base64
from pathlib import Path
from openai import OpenAI
import pypdf
import pymupdf
import openpyxl
import xlrd
import docx

# Базовый адрес ProxyAPI для OpenAI-совместимых запросов
DEFAULT_BASE_URL = "https://api.proxyapi.ru/v1"

# Цепочка моделей по умолчанию: сначала быстрая основная, при ее сбое — резервная
DEFAULT_MODELS = [
    "anthropic/claude-haiku-5-5",
    "google/gemini-3.5-flash-lite",
]


class AICascadeClient:
    """
    Клиент для каскадного опроса моделей ИИ с поддержкой чтения файлов разных форматов.
    """

    def __init__(
        self,
        api_key: str = None,
        base_url: str = DEFAULT_BASE_URL,
        models: list = None,
    ):
        """
        Инициализация клиента.
        :param api_key: API-ключ по умолчанию (если не передан, ищется в переменной PROXYAPI_KEY).
        :param base_url: Базовый URL сервиса (по умолчанию https://proxyapi.ru).
        :param models: Список моделей в порядке приоритета (строки или словари с ключами).
        """
        self.default_api_key = (api_key or os.getenv("PROXYAPI_KEY") or "").strip()
        self.default_base_url = base_url.strip()
        self.models = models or DEFAULT_MODELS

        # Кэш подключений: храним созданные объекты OpenAI по паре (ключ, url),
        # чтобы не создавать новое соединение на каждый файл
        self._clients_cache: dict[tuple[str, str], OpenAI] = {}

    def _get_client(self, api_key: str, base_url: str) -> OpenAI:
        """Возвращает готовый клиент OpenAI для указанного ключа и адреса."""
        key = (api_key or self.default_api_key).strip()
        url = (base_url or self.default_base_url).strip()
        if not key:
            raise ValueError("Не указан API_KEY (ни в параметрах класса, ни в переменной окружения PROXYAPI_KEY)")

        cache_id = (key, url)
        if cache_id not in self._clients_cache:
            self._clients_cache[cache_id] = OpenAI(api_key=key, base_url=url)
        return self._clients_cache[cache_id]

    def _read_xlsx(self, file_path: Path) -> str:
        """Извлекает текст из современного Excel (.xlsx). Берет первые 3 листа и до 80 строк."""
        wb = openpyxl.load_workbook(str(file_path), data_only=True, read_only=True)
        lines = []
        for sheet_name in wb.sheetnames[:3]:
            sheet = wb[sheet_name]
            lines.append(f"--- Лист: {sheet_name} ---")
            for row in sheet.iter_rows(max_row=80, values_only=True):
                row_vals = [str(cell).strip() for cell in row if cell is not None and str(cell).strip()]
                if row_vals:
                    lines.append(" | ".join(row_vals))
        wb.close()
        return "\n".join(lines)[:6000]

    def _read_xls(self, file_path: Path) -> str:
        """Извлекает текст из старого формата Excel 97-2003 (.xls)."""
        wb = xlrd.open_workbook(str(file_path))
        lines = []
        for sheet in wb.sheets()[:3]:
            lines.append(f"--- Лист: {sheet.name} ---")
            for row_idx in range(min(sheet.nrows, 80)):
                row_vals = [
                    str(sheet.cell_value(row_idx, col_idx)).strip()
                    for col_idx in range(sheet.ncols)
                    if str(sheet.cell_value(row_idx, col_idx)).strip()
                ]
                if row_vals:
                    lines.append(" | ".join(row_vals))
        return "\n".join(lines)[:6000]
    def _read_docx(self, file_path: Path) -> str:
        """Извлекает текст из современного Word (.docx), включая абзацы и таблицы."""
        doc = docx.Document(str(file_path))
        parts = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables[:5]:
            for row in table.rows[:50]:
                row_vals = [cell.text.strip().replace("\n", " ") for cell in row.cells if cell.text.strip()]
                if row_vals:
                    parts.append(" | ".join(row_vals))
        return "\n".join(parts)[:6000]

    def _read_doc(self, file_path: Path) -> str:
        """
        Извлекает текст из старого Word 97-2003 (.doc).
        Сначала пробует открыть через установленный MS Word, при его отсутствии — читает текст напрямую.
        """
        try:
            import win32com.client
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = False
            try:
                doc = word.Documents.Open(str(file_path.resolve()), ReadOnly=True)
                text = doc.Content.Text
                doc.Close(False)
                return text.strip()[:6000]
            finally:
                word.Quit()
        except Exception:
            # Резервный парсер, если MS Word не установлен на ПК
            raw = file_path.read_bytes()
            chunks = re.findall(
                r"(?:[А-Яа-яЁёA-Za-z0-9\s.,:;\"'№\-/()]{6,})",
                raw.decode("cp1251", errors="ignore"),
            )
            return "\n".join(chunks)[:6000]

    def _prepare_file_payload(self, file_path: Path, auto_rotate: bool = True) -> dict | None:
        """
        Определяет тип файла и подготавливает данные для отправки в ИИ:
        - Если это текстовый документ -> возвращает {"type": "text", "content": "..."}
        - Если это скан или картинка -> возвращает {"type": "image", "content": "base64...", "mime": "image/jpeg"}
        """
        ext = file_path.suffix.lower()

        # 1. PDF-документы
        if ext == ".pdf":
            # Шаг 1А: Пробуем вытащить готовый текстовый слой (быстро и дешево)
            try:
                reader = pypdf.PdfReader(str(file_path))
                text = "\n".join((p.extract_text() or "") for p in reader.pages[:2])
                if len(text.strip()) > 100:
                    return {"type": "text", "content": text[:6000]}
            except Exception:
                pass

            # Шаг 1Б: Если текста нет (документ отсканирован), рендерим 1-ю страницу в картинку
            try:
                doc = pymupdf.open(str(file_path))
                page = doc.load_page(0)
                # Если страница шире своей высоты (альбомная), поворачиваем на 90 градусов
                if auto_rotate and page.rect.width > page.rect.height:
                    page.set_rotation((page.rotation + 90) % 360)
                # dpi=140 и качество 80% дают четкий текст без превышения лимита веса запроса (ошибка 413)
                pix = page.get_pixmap(dpi=140)
                img_bytes = pix.tobytes("jpg", jpg_quality=80)
                doc.close()  # Обязательно закрываем файл, чтобы Windows разрешила его потом переместить
                return {
                    "type": "image",
                    "content": base64.b64encode(img_bytes).decode("utf-8"),
                    "mime": "image/jpeg",
                }
            except Exception as e:
                print(f"  [Ошибка чтения PDF {file_path.name}]: {e}")
                return None

        # 2. Обычные изображения (фотографии и сканы)
        elif ext in {".jpg", ".jpeg", ".png", ".webp"}:
            mime = "image/jpeg" if ext in {".jpg", ".jpeg"} else f"image/{ext.lstrip('.')}"
            b64 = base64.b64encode(file_path.read_bytes()).decode("utf-8")
            return {"type": "image", "content": b64, "mime": mime}

        # 3. Таблицы Excel
        elif ext in {".xlsx", ".xls"}:
            try:
                text = self._read_xlsx(file_path) if ext == ".xlsx" else self._read_xls(file_path)
                return {"type": "text", "content": text} if text.strip() else None
            except Exception as e:
                print(f"  [Ошибка чтения Excel {file_path.name}]: {e}")
                return None

        # 4. Документы Word
        elif ext in {".docx", ".doc"}:
            try:
                text = self._read_docx(file_path) if ext == ".docx" else self._read_doc(file_path)
                return {"type": "text", "content": text} if text.strip() else None
            except Exception as e:
                print(f"  [Ошибка чтения Word {file_path.name}]: {e}")
                return None

        # 5. Текстовые файлы и выгрузки
        elif ext in {".txt", ".csv", ".json", ".xml"}:
            try:
                text = file_path.read_text(encoding="utf-8", errors="ignore")[:6000]
                return {"type": "text", "content": text} if text.strip() else None
            except Exception as e:
                print(f"  [Ошибка чтения текста {file_path.name}]: {e}")
                return None

        return None

    def _call_single_model(
        self,
        model_cfg: str | dict,
        system_prompt: str,
        payload: dict,
        user_hint: str,
    ) -> dict:
        """Выполняет запрос к одной конкретной модели и парсит JSON-ответ."""
        # Определяем имя модели и нужный API-ключ
        if isinstance(model_cfg, dict):
            model_name = model_cfg["model"]
            client = self._get_client(model_cfg.get("api_key"), model_cfg.get("base_url"))
        else:
            model_name = model_cfg
            client = self._get_client(self.default_api_key, self.default_base_url)

        # Формируем сообщение в зависимости от типа данных (текст или картинка)
        if payload["type"] == "text":
            user_content = f"{user_hint}\n\nСодержимое документа:\n{payload['content']}"
        else:
            user_content = [
                {"type": "text", "text": user_hint},
                {
                    "type": "image_url",
                    "image_url": {"url": f"data:{payload['mime']};base64,{payload['content']}"},
                },
            ]

        kwargs = {
            "model": model_name,
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_content},
            ],
            "max_tokens": 2048,
        }

        # Для моделей Anthropic принудительно отключаем блок размышлений (thinking),
        # чтобы экономить токены и избежать пустых ответов
        if "anthropic" in model_name.lower():
            kwargs["extra_body"] = {"thinking": {"type": "disabled"}}

        response = client.chat.completions.create(**kwargs)
        content = response.choices[0].message.content
        if not content or not content.strip():
            raise ValueError("Пустой ответ от модели")

        # Убираем возможную обертку ```json ... ``` перед превращением в словарь
        raw = re.sub(r"^```(?:json)?|```$", "", content.strip(), flags=re.MULTILINE).strip()
        return json.loads(raw)

    def ask_json(
        self,
        system_prompt: str,
        file_path: str | Path = None,
        text: str = None,
        user_hint: str = "Извлеки данные по инструкции.",
        fallback_result: dict = None,
    ) -> dict:
        """
        Главный публичный метод для вызова из ваших проектов.
        По очереди опрашивает модели из списка self.models, пока одна из них не вернет валидный JSON.

        :param system_prompt: Системная инструкция (кого искать и в каком формате вернуть JSON).
        :param file_path: Путь к файлу (PDF, картинка, Excel, Word и т.д.).
        :param text: Готовый текст (если передаете не файл, а строку).
        :param user_hint: Короткая подсказка в пользовательском сообщении.
        :param fallback_result: Словарь, который вернется, если ни одна модель не смогла прочитать документ.
        :return: Распознанный словарь (dict).
        """
        if file_path:
            path = Path(file_path)
            payload = self._prepare_file_payload(path)
            user_hint = f"Имя файла: {path.name}. {user_hint}"
        elif text:
            payload = {"type": "text", "content": text}
        else:
            return fallback_result or {}

        # Если файл пустой или неподдерживаемого формата — сразу возвращаем заглушку без траты токенов
        if not payload:
            return fallback_result or {}

        # Каскадный перебор моделей: первая рабочая возвращает результат, при сбое идет следующая
        for model_cfg in self.models:
            label = model_cfg["model"] if isinstance(model_cfg, dict) else model_cfg
            try:
                return self._call_single_model(model_cfg, system_prompt, payload, user_hint)
            except Exception as e:
                print(f"  [Сбой модели {label}]: {e}. Пробую следующую...")

        return fallback_result or {}
