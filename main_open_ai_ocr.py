from __future__ import annotations
import asyncio
import logging
import sys
import os
import json

logging.basicConfig(
    level=logging.INFO,
    format="%(levelname)s:%(name)s:%(message)s",
    force=True,
)
logger = logging.getLogger(__name__)
import re
import gspread
from google.oauth2.service_account import Credentials

# Устанавливаем UTF-8 для всех операций
sys.stdout.reconfigure(encoding='utf-8')
os.environ['PYTHONUTF8'] = '1' 

from telegram import Update
from telegram.error import NetworkError, TimedOut
from telegram.ext import ApplicationBuilder, MessageHandler, CommandHandler, filters, ContextTypes
from openai import OpenAI
from telegram.request import HTTPXRequest

# Таймауты к api.telegram.org (по умолчанию в библиотеке ~5 с — мало при OCR и 2–3 вызовах OpenAI).
TELEGRAM_HTTP_TIMEOUT = 120.0
TELEGRAM_HTTP_RETRIES = 3

from io import BytesIO
from typing import Optional

from docx import Document

from pypdf import PdfReader

from pdf2image import convert_from_bytes
from PIL import Image
import pytesseract

POPPLER_PATH = r"C:\Release-25.12.0-0\poppler-25.12.0\Library\bin"
TESSERACT_CMD = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
TESSDATA_PREFIX = r"C:\Program Files\Tesseract-OCR\tessdata"
# Google Sheets
GOOGLE_SHEET_ID = "1yDVrXSffasFy7SfmWEhCds_dstQat3bTgrnhsk4g7ds"
GOOGLE_SHEET_NAME = "Камеры"

# Первая строка листа — заголовки столбцов. Ключ: текст ячейки (после strip).
# Значение: ключ в JSON от ассистента (generate_site_info).
# Столбцы без записи в словаре: в data ищется ключ с тем же имени, что и заголовок.
GOOGLE_SHEET_COLUMN_TO_JSON_KEY: dict[str, str] = {
    "Название": "название",
    "Название товара": "название",
    "Описание": "описание",
    "Краткое описание": "описание",
    "Преимущества": "преимущества",
    "Характеристики": "характеристики",
    # тот же структурированный список, что и в «Характеристики»
    "tech_specs_table_html": "характеристики",
}

# Варианты ключей в JSON от ассистента → каноническое имя для Sheets.
JSON_FIELD_ALIASES: dict[str, tuple[str, ...]] = {
    "название": ("название", "наименование", "name", "title", "Название"),
    "описание": ("описание", "description", "Описание"),
    "преимущества": (
        "преимущества",
        "преимущество",
        "advantages",
        "benefits",
        "Преимущества",
        "pros",
    ),
    "характеристики": ("характеристики", "features", "Характеристики"),
}

# Каноническая структура карточки (system instructions + сборка в Python).
SITE_CARD_SECTION_TITLE = "* Название товара"
SITE_CARD_SECTION_DESC = "* Краткое описание"
SITE_CARD_SECTION_PROS = "* Преимущества (не более 4-5 преимуществ)"
SITE_CARD_SECTION_FEATURES = "* Характеристики"

# ITK-код (ITK-LWIR-640-CL) — в «Артикул»; заводское имя (SMQ15-R) — в «Модель».
ITK_ARTICLE_FIELD_KEYS: tuple[str, ...] = (
    "Артикул",
    "артикул",
    "SKU",
    "sku",
    "Модель",
    "модель",
    "Model",
)
FACTORY_MODEL_FIELD_KEYS: tuple[str, ...] = (
    "Модель",
    "модель",
    "Model",
    "Номер модели",
    "Part number",
    "Заводское наименование",
    "заводское наименование",
)

ITK_PRODUCT_CODE_RE = re.compile(r"^ITK-", re.IGNORECASE)

PRODUCT_TITLE_FORMAT_HINT = """
Переименование по правилам из system instruction (ITK-LWIR-AAA-BBB и т.д.) — обязательно.
  "тип_изделия" — категория (строка 1 наименования);
  "Артикул" в tech_specs_variants — ваш ITK-код после переименования (ITK-LWIR-AAA-BBB);
  "Модель" — заводское имя из PDF (SMQ15-R), не подставлять вместо ITK-кода.
Можно также заполнить "название" двумя строками: тип + ITK-код (скрипт это сохранит).
"""

SITE_OUTPUT_JSON_HINT = """
КРИТИЧЕСКОЕ ПРАВИЛО: верни только JSON (без markdown), не склеивай секции в один абзац.
поля:
  "тип_изделия" — обязательно (для наименования, строка 1);
  "описание" — 1–2 абзаца, между абзацами \\n\\n;
  "преимущества" — массив из 4–5 строк (каждая строка = один пункт, без «*» и нумерации);
  "характеристики" — для каталога: заполняется через tech_specs_variants (см. ниже);
  для сайта: краткий массив свойств «параметр: значение» или пустой массив, если детали в каталоге.
Заголовки секций (* Название товара и т.д.) в значения полей НЕ пиши — их добавит скрипт.
Скрипт запишет в таблицу характеристики как "параметр": "значение" (по строке на пару).
"""

# Не выводить в таблицу характеристик (колонка Sheets / блок * Характеристики).
TECH_SPECS_EXCLUDED_FROM_TABLE: tuple[str, ...] = (
    "Модель",
    "модель",
    "Model",
)

# Запасной набор полей, если каталог не вернул tech_specs_keys (камеры).
TECH_SPECS_BLOCK_KEYS_FALLBACK: tuple[str, ...] = (
    "Оптический размер",
    "Размер пикселя",
    "Тип затвора",
    "Разрешение",
    "Частота кадров",
    "Цвет",
    "Энергопотребление",
    "Тип крепления объектива",
)


def filter_tech_spec_keys(keys: tuple[str, ...]) -> tuple[str, ...]:
    excluded = {k.casefold() for k in TECH_SPECS_EXCLUDED_FROM_TABLE}
    return tuple(k for k in keys if k.casefold() not in excluded)


def tech_specs_keys_from_catalog(catalog: dict) -> tuple[str, ...]:
    """Порядок полей характеристик из ответа CATALOG_ASSISTANT (без служебных полей)."""
    raw = catalog.get("tech_specs_keys") or catalog.get("ключи_характеристик")
    keys: tuple[str, ...] = ()
    if isinstance(raw, list) and raw:
        keys = tuple(str(k).strip() for k in raw if str(k).strip())
    if not keys:
        variants = catalog.get("tech_specs_variants")
        if isinstance(variants, list) and variants and isinstance(variants[0], dict):
            keys = tuple(str(k) for k in variants[0].keys())
    if not keys:
        keys = TECH_SPECS_BLOCK_KEYS_FALLBACK
    return filter_tech_spec_keys(keys)


def format_spec_kv_line(key: str, value) -> str:
    k = str(key).strip()
    v = str(value if value is not None else "").replace("\\", "\\\\").replace('"', '\\"')
    return f'    "{k}": "{v}",'


def format_spec_dict(row: dict, block_keys: tuple[str, ...] | None = None) -> str:
    keys = block_keys or tuple(row.keys())
    lines: list[str] = []
    for key in keys:
        if key not in row:
            continue
        val = row.get(key, "")
        if val is None or (isinstance(val, str) and not val.strip()):
            continue
        lines.append(format_spec_kv_line(key, val))
    if not lines:
        for key, val in row.items():
            if val is None or (isinstance(val, str) and not str(val).strip()):
                continue
            lines.append(format_spec_kv_line(key, val))
    return "\n".join(lines)


def format_tech_specs_blocks(
    variants: list,
    block_keys: tuple[str, ...] | None = None,
) -> str:
    """
    Собирает текст из нескольких модификаций: блоки через пустую строку,
    внутри блока — строки    "Ключ": "значение",
    """
    keys = block_keys or TECH_SPECS_BLOCK_KEYS_FALLBACK
    blocks: list[str] = []
    for row in variants:
        if not isinstance(row, dict):
            continue
        block = format_spec_dict(row, keys)
        if block:
            blocks.append(block)
    return "\n\n".join(blocks).strip()


def _split_key_value_line(line: str) -> tuple[str, str] | None:
    line = line.strip().rstrip(",")
    if not line:
        return None
    m = re.match(r'^"([^"]+)"\s*:\s*"(.*)"\s*,?$', line)
    if m:
        return m.group(1), m.group(2)
    if ":" in line:
        key, _, val = line.partition(":")
        key, val = key.strip(), val.strip()
        if key:
            return key, val
    return None


def _looks_structured_kv(text: str) -> bool:
    return bool(re.search(r'"\s*[^"]+\s*"\s*:\s*"', str(text or "")))


def format_structured_characteristics(
    val,
    *,
    variants: list | None = None,
    block_keys: tuple[str, ...] | None = None,
) -> str:
    """Список для Google Sheets: "параметр": "значение" на каждой строке."""
    if isinstance(variants, list) and variants:
        return format_tech_specs_blocks(variants, block_keys)

    if isinstance(val, dict):
        return format_spec_dict(val, block_keys)

    if isinstance(val, str) and _looks_structured_kv(val):
        return val.strip()

    pairs: list[tuple[str, str]] = []
    if isinstance(val, list):
        for item in val:
            if isinstance(item, dict):
                for k, v in item.items():
                    if v is not None and str(v).strip():
                        pairs.append((str(k), str(v)))
            else:
                pair = _split_key_value_line(str(item))
                if pair:
                    pairs.append(pair)
    elif isinstance(val, str) and val.strip():
        for line in val.replace("\r\n", "\n").split("\n"):
            pair = _split_key_value_line(line)
            if pair:
                pairs.append(pair)

    if not pairs:
        return ""
    return "\n".join(format_spec_kv_line(k, v) for k, v in pairs)


def structured_characteristics_to_display_lines(text: str) -> list[str]:
    """Читаемые строки для секции * Характеристики в Telegram."""
    lines: list[str] = []
    for raw in str(text or "").split("\n"):
        pair = _split_key_value_line(raw)
        if pair:
            lines.append(f"{pair[0]}: {pair[1]}")
        elif raw.strip():
            lines.append(raw.strip())
    return lines


def _split_list_items(val, *, max_items: int | None = None) -> list[str]:
    if isinstance(val, list):
        items = [str(x).strip() for x in val if str(x).strip()]
    else:
        s = str(val or "").replace("\r\n", "\n").strip()
        if not s:
            return []
        items: list[str] = []
        for line in s.split("\n"):
            line = line.strip()
            if not line:
                continue
            for prefix in ("• ", "•", "- ", "-", "* ", "*", "— ", "– "):
                if line.startswith(prefix):
                    line = line[len(prefix) :].strip()
                    break
            if len(line) > 2 and line[0].isdigit() and "." in line[:4]:
                line = line.split(".", 1)[-1].strip()
            if line:
                items.append(line)
    if max_items is not None:
        items = items[:max_items]
    return items


def _format_paragraphs(val) -> str:
    s = str(val or "").replace("\r\n", "\n").strip()
    if not s:
        return ""
    if "\n\n" in s:
        return s
    sentences = [p.strip() for p in s.replace("\n", " ").split(". ") if p.strip()]
    if len(sentences) <= 2:
        return s
    mid = max(1, len(sentences) // 2)
    p1 = ". ".join(sentences[:mid])
    p2 = ". ".join(sentences[mid:])
    if not p1.endswith("."):
        p1 += "."
    if p2 and not p2.endswith("."):
        p2 += "."
    return f"{p1}\n\n{p2}"


def format_full_site_card(data: dict) -> str:
    """Текст карточки строго по шаблону system instructions."""
    title = str(data.get("название", "")).strip()
    desc = _format_paragraphs(data.get("описание", ""))
    pros_lines = _split_list_items(data.get("преимущества", ""), max_items=5)
    chars_raw = data.get("характеристики", "")
    if _looks_structured_kv(str(chars_raw)):
        feat_lines = structured_characteristics_to_display_lines(str(chars_raw))
    else:
        feat_lines = _split_list_items(chars_raw)

    blocks: list[str] = [
        SITE_CARD_SECTION_TITLE,
        title,
        "",
        SITE_CARD_SECTION_DESC,
        desc,
        "",
        SITE_CARD_SECTION_PROS,
        "",
    ]
    blocks.extend(pros_lines)
    blocks.extend(["", SITE_CARD_SECTION_FEATURES])
    if feat_lines:
        blocks.extend(feat_lines)
    else:
        blocks.append("")
    return "\n".join(blocks).strip()


def apply_site_output_format(data: dict) -> dict:
    """Нормализует поля для Sheets и собирает site_card_text по шаблону."""
    out = extract_site_fields_from_monolith(dict(data))
    out["название"] = str(out.get("название", "")).replace("\r\n", "\n").strip()
    if not out["название"]:
        out["название"] = resolve_product_title(out)
    out["описание"] = _format_paragraphs(out.get("описание", ""))
    out["преимущества"] = "\n".join(
        _split_list_items(out.get("преимущества", ""), max_items=5)
    )
    variants = out.get("tech_specs_variants")
    keys = None
    if isinstance(variants, list) and variants:
        keys = tech_specs_keys_from_catalog(out)
    out["характеристики"] = format_structured_characteristics(
        out.get("характеристики", ""),
        variants=variants if isinstance(variants, list) else None,
        block_keys=keys,
    )
    out["site_card_text"] = format_full_site_card(out)
    return out


def extract_site_fields_from_monolith(data: dict) -> dict:
    """Если модель вернула всю карточку одним полем — разбираем по заголовкам секций."""
    out = dict(data)
    blob = ""
    for key in ("описание", "catalog_text", "текст_каталога", "каталог", "site_card_text"):
        val = out.get(key)
        if isinstance(val, str) and "* " in val.lower() and "название" in val.lower():
            blob = val
            break
    if not blob:
        return out

    chunks = re.split(r"(?im)^\*\s+", blob.strip())
    section_map = {
        "название товара": "название",
        "название": "название",
        "краткое описание": "описание",
        "описание": "описание",
        "преимущества": "преимущества",
        "характеристики": "характеристики",
    }
    for chunk in chunks:
        if not chunk.strip():
            continue
        lines = chunk.split("\n", 1)
        head = lines[0].strip().lower()
        body = lines[1].strip() if len(lines) > 1 else ""
        head = head.split("(")[0].strip()
        for prefix, field in section_map.items():
            if head.startswith(prefix):
                if body and not str(out.get(field, "")).strip():
                    out[field] = body
                break
    return out


def catalog_text_for_user(catalog: dict) -> str:
    if str(catalog.get("site_card_text", "")).strip():
        text = catalog["site_card_text"]
    elif any(str(catalog.get(k, "")).strip() for k in ("название", "описание", "преимущества", "характеристики")):
        text = format_full_site_card(catalog)
    else:
        for key in ("catalog_text", "текст_каталога", "каталог"):
            val = catalog.get(key)
            if isinstance(val, str) and val.strip():
                text = val
                break
        else:
            parts: list[str] = []
            if catalog.get("тип_изделия"):
                parts.append(f"Тип изделия: {catalog['тип_изделия']}")
            text = "\n\n".join(parts) if parts else json.dumps(
                catalog, ensure_ascii=False, indent=2
            )

    return text


def _is_itk_product_code(value: str) -> bool:
    return bool(ITK_PRODUCT_CODE_RE.match((value or "").strip()))


def _field_from_variants(data: dict, keys: tuple[str, ...]) -> str:
    variants = data.get("tech_specs_variants")
    if not isinstance(variants, list):
        return ""
    for row in variants:
        if not isinstance(row, dict):
            continue
        for key in keys:
            val = str(row.get(key, "")).strip()
            if val:
                return val
    return ""


def _extract_itk_article_from_variants(data: dict) -> str:
    """ITK-код из вариантов (сначала поля артикула, только значения ITK-*)."""
    variants = data.get("tech_specs_variants")
    if not isinstance(variants, list):
        return ""
    for row in variants:
        if not isinstance(row, dict):
            continue
        for key in ITK_ARTICLE_FIELD_KEYS:
            val = str(row.get(key, "")).strip()
            if val and _is_itk_product_code(val):
                return val
    return ""


def _extract_factory_model_from_variants(data: dict) -> str:
    return _field_from_variants(data, FACTORY_MODEL_FIELD_KEYS)


def _extract_article_from_name(data: dict) -> tuple[str, str]:
    """
    Разбор поля «название», если модель вернула готовый текст.
    Возвращает (тип_изделия_часть, артикул) — любая часть может быть пустой.
    """
    raw = str(data.get("название", "")).replace("\r\n", "\n").strip()
    if not raw:
        return "", ""
    if "\n" in raw:
        lines = [ln.strip() for ln in raw.split("\n") if ln.strip()]
        if len(lines) >= 2:
            tipo = lines[0].rstrip(":").strip()
            return tipo, lines[-1]
        if len(lines) == 1:
            raw = lines[0]
    if ":" in raw:
        left, _, right = raw.partition(":")
        left, right = left.strip(), right.strip()
        if right:
            return left, right
    return "", raw


def build_product_title(product_type: str, article: str) -> str:
    """Две строки: тип изделия: \\n артикул (как в system prompt)."""
    product_type = product_type.strip()
    article = article.strip()
    if product_type and article:
        line1 = product_type if product_type.endswith(":") else f"{product_type}:"
        return f"{line1}\n{article}"
    if article:
        return article
    if product_type:
        return product_type if product_type.endswith(":") else f"{product_type}:"
    return ""


def resolve_product_title(catalog: dict, site: dict | None = None) -> str:
    """
    Наименование: тип изделия + ITK-код.
    Приоритет — переименование ассистента (название / Артикул ITK-*), не заводская «Модель».
    """
    site = site or {}
    product_type = (
        str(catalog.get("тип_изделия", "")).strip()
        or str(site.get("тип_изделия", "")).strip()
    )

    for source in (catalog, site):
        raw_name = str(source.get("название", "")).replace("\r\n", "\n").strip()
        if not raw_name:
            continue
        tipo_from_name, article_from_name = _extract_article_from_name(source)
        tipo = product_type or tipo_from_name
        if _is_itk_product_code(article_from_name):
            return build_product_title(tipo, article_from_name)
        if "\n" in raw_name:
            last_line = raw_name.split("\n")[-1].strip()
            if _is_itk_product_code(last_line):
                return build_product_title(tipo, last_line)
        if _is_itk_product_code(raw_name):
            return raw_name

    article = (
        _extract_itk_article_from_variants(catalog)
        or _extract_itk_article_from_variants(site)
    )
    if not article:
        article = (
            _extract_factory_model_from_variants(catalog)
            or _extract_factory_model_from_variants(site)
        )

    built = build_product_title(product_type, article)
    if built:
        return built

    for source in (catalog, site):
        name = str(source.get("название", "")).replace("\r\n", "\n").strip()
        if name:
            return name
    return ""


def merge_site_with_catalog(site: dict, catalog: dict) -> dict:
    """Карточка сайта + теххарактеристики из каталога (тип изделия и поля)."""
    merged = normalize_assistant_fields(site)
    catalog_norm = normalize_assistant_fields(catalog)
    merged["название"] = resolve_product_title(catalog_norm, merged)
    for field in ("преимущества", "описание", "характеристики"):
        if not str(merged.get(field, "")).strip() and str(
            catalog_norm.get(field, "")
        ).strip():
            merged[field] = catalog_norm[field]
    product_type = catalog.get("тип_изделия")
    if product_type:
        merged["тип_изделия"] = str(product_type)
    keys = tech_specs_keys_from_catalog(catalog)
    variants = catalog.get("tech_specs_variants")
    if isinstance(variants, list) and variants:
        merged["tech_specs_variants"] = variants
        structured = format_tech_specs_blocks(variants, keys)
        merged["характеристики"] = structured
    return apply_site_output_format(merged)


def normalize_assistant_fields(data: dict) -> dict:
    """Приводит ответ ассистента к каноническим ключам (название, преимущества, …)."""
    out = dict(data)
    for canonical, aliases in JSON_FIELD_ALIASES.items():
        if str(out.get(canonical, "")).strip():
            continue
        for alias in aliases:
            if alias not in out:
                continue
            val = out[alias]
            if val is None:
                continue
            if isinstance(val, str) and not val.strip():
                continue
            out[canonical] = val
            break
    return out


def _coerce_sheet_cell_value(val) -> str:
    if val is None:
        return ""
    if isinstance(val, list):
        parts = [str(x).strip() for x in val if x is not None and str(x).strip()]
        return "\n".join(parts)
    if isinstance(val, dict):
        return json.dumps(val, ensure_ascii=False)
    return str(val)


def _json_key_for_sheet_header(header: str) -> str:
    label = (header or "").strip()
    if not label:
        return ""
    if label in GOOGLE_SHEET_COLUMN_TO_JSON_KEY:
        return GOOGLE_SHEET_COLUMN_TO_JSON_KEY[label]
    lower = label.lower()
    for sheet_header, json_key in GOOGLE_SHEET_COLUMN_TO_JSON_KEY.items():
        if sheet_header.lower() == lower:
            return json_key
    return label


def _sheet_cell_for_header(header: str, data: dict) -> str:
    label = (header or "").strip()
    if not label:
        return ""
    json_key = _json_key_for_sheet_header(label)
    val = data.get(json_key, "")
    return _coerce_sheet_cell_value(val)


def _google_service_account_path() -> str:
    explicit = (os.getenv("GOOGLE_SERVICE_ACCOUNT_FILE") or "").strip()
    if explicit and os.path.isfile(explicit):
        return explicit
    for name in ("google_service_account.json", "service_account.json"):
        if os.path.isfile(name):
            return name
    raise FileNotFoundError(
        "Не найден JSON ключа сервисного аккаунта: положите "
        "google_service_account.json или service_account.json рядом с ботом "
        "или задайте GOOGLE_SERVICE_ACCOUNT_FILE в .env."
    )

from src import OPENAI_API_KEY, TELEGRAM_TOKEN, CATALOG_ASSISTANT_ID, SITE_ASSISTANT_ID

from ingest.clean import clean_text
from pipeline.indexing import index_product_document
from pipeline.answer_question import answer_product_question

CATALOG_DEBUG_JSON_FILE = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    "catalog_last.json",
)


def dump_catalog_response(filename: str, data: dict) -> None:
    """Видимый вывод ответа CATALOG_ASSISTANT: терминал + файл catalog_last.json."""
    payload = json.dumps(data, ensure_ascii=False, indent=2)
    print(
        f"\n{'=' * 24} CATALOG_ASSISTANT JSON: {filename} {'=' * 24}\n"
        f"{payload}\n"
        f"{'=' * 72}\n",
        flush=True,
    )
    try:
        with open(CATALOG_DEBUG_JSON_FILE, "w", encoding="utf-8") as f:
            f.write(payload)
        print(f"Сохранено в файл: {CATALOG_DEBUG_JSON_FILE}\n", flush=True)
    except OSError as err:
        logger.warning("Не удалось записать %s: %s", CATALOG_DEBUG_JSON_FILE, err)
    logger.info("CATALOG_ASSISTANT JSON: %s (%s символов)", filename, len(payload))


async def _telegram_retry(coro_factory, action: str):
    """Повтор запроса к Telegram при TimedOut / NetworkError."""
    last_err: Exception | None = None
    for attempt in range(TELEGRAM_HTTP_RETRIES):
        try:
            return await coro_factory()
        except (TimedOut, NetworkError) as err:
            last_err = err
            logger.warning(
                "Telegram %s: попытка %s/%s — %s",
                action,
                attempt + 1,
                TELEGRAM_HTTP_RETRIES,
                err,
            )
            if attempt + 1 < TELEGRAM_HTTP_RETRIES:
                await asyncio.sleep(2 * (attempt + 1))
    assert last_err is not None
    raise last_err


async def safe_edit_status(status_msg, text: str, *, bot, chat_id: int) -> None:
    try:
        await _telegram_retry(lambda: status_msg.edit_text(text), "edit_text")
    except (TimedOut, NetworkError):
        logger.warning("edit_text не удался, отправляю новое сообщение")
        await _telegram_retry(
            lambda: bot.send_message(chat_id=chat_id, text=text),
            "send_message",
        )


async def safe_send_text(bot, chat_id: int, text: str, *, max_len: int = 3500) -> None:
    for i in range(0, len(text), max_len):
        chunk = text[i : i + max_len]
        await _telegram_retry(
            lambda c=chunk: bot.send_message(chat_id=chat_id, text=c),
            "send_message",
        )


def build_telegram_application():
    request = HTTPXRequest(
        connect_timeout=TELEGRAM_HTTP_TIMEOUT,
        read_timeout=TELEGRAM_HTTP_TIMEOUT,
        write_timeout=TELEGRAM_HTTP_TIMEOUT,
        pool_timeout=TELEGRAM_HTTP_TIMEOUT,
        media_write_timeout=TELEGRAM_HTTP_TIMEOUT,
    )
    return ApplicationBuilder().token(TELEGRAM_TOKEN).request(request).build()


# OCR функции
def extract_text_from_txt_bytes(data: bytes) -> str:
    return data.decode("utf-8", errors="replace").strip()

def extract_text_from_docx_bytes(data: bytes) -> str:
    """
    Текст из .docx (параграфы + таблицы) из bytes.
    """
    doc = Document(BytesIO(data))
    parts: list[str] = []

    # Параграфы
    for p in doc.paragraphs:
        t = (p.text or "").strip()
        if t:
            parts.append(t)

    # Таблицы
    for table in doc.tables:
        for row in table.rows:
            cells = []
            for cell in row.cells:
                cell_text = (cell.text or "").strip()
                if cell_text:
                    cell_text = " ".join(cell_text.split())
                cells.append(cell_text)
            line = "\t".join(cells).strip()
            if line:
                parts.append(line)

    return "\n".join(parts).strip()


def extract_text_from_pdf_bytes(data: bytes) -> str:
    """
    Извлекает текст из "текстового" PDF (не скан).
    """
    reader = PdfReader(BytesIO(data))
    parts: list[str] = []
    for page in reader.pages:
        t = (page.extract_text() or "").strip()
        if t:
            parts.append(t)
    return "\n\n".join(parts).strip()


def ocr_pdf_bytes(
    
    pdf_data: bytes,
    lang: str = "rus+eng",
    dpi: int = 300,
    max_pages: Optional[int] = None,
    tesseract_cmd: Optional[str] = None,
    poppler_path: Optional[str] = None,
) -> str:

    pytesseract.pytesseract.tesseract_cmd = TESSERACT_CMD
    os.environ["TESSDATA_PREFIX"] = TESSDATA_PREFIX
    """
    OCR для сканированного PDF (текст как картинка).
    - lang: "rus+eng" (если нужен русский)
    - dpi: 300 обычно оптимально
    - max_pages: ограничение страниц (ускоряет)
    - tesseract_cmd: путь к tesseract.exe, если не в PATH
    - poppler_path: путь к папке Poppler\\bin, если не в PATH
    """
    if tesseract_cmd:
        pytesseract.pytesseract.tesseract_cmd = tesseract_cmd

    # --- DIAG poppler ---
    print("DBG poppler_path passed:", poppler_path)
    if poppler_path:
        print("DBG pdfinfo exists:",
              os.path.exists(os.path.join(poppler_path, "pdfinfo.exe")))
    else:
        print("DBG poppler_path is None")

    images = convert_from_bytes(
        pdf_data,
        dpi=dpi,
        fmt="png",
        poppler_path=poppler_path,
    )

    if max_pages is not None:
        images = images[:max_pages]

    texts: list[str] = []
    for idx, img in enumerate(images, start=1):
        # Чуть улучшаем OCR: в градации серого
        gray = img.convert("L")

        page_text = pytesseract.image_to_string(
            gray,
            lang=lang,
            config="--oem 3 --psm 6"
        ).strip()

        if page_text:
            texts.append(f"[Page {idx}]\n{page_text}")

    return "\n\n".join(texts).strip()

def extract_text_pdf_auto(
    pdf_data: bytes,
    lang: str = "rus+eng",
    dpi: int = 300,
    max_pages: Optional[int] = 10,
    min_plain_chars: int = 200,
    tesseract_cmd: Optional[str] = None,
    poppler_path: Optional[str] = None,
) -> str:
    """
    1) Пытается извлечь обычный текст из PDF.
    2) Если текста мало — считает, что это скан, и запускает OCR.
    """
    plain = ""
    try:
        plain = extract_text_from_pdf_bytes(pdf_data)
    except Exception:
        plain = ""

    if len(plain) >= min_plain_chars:
        return plain

    return ocr_pdf_bytes(
        pdf_data=pdf_data,
        lang=lang,
        dpi=dpi,
        max_pages=max_pages,
        tesseract_cmd=tesseract_cmd,
        poppler_path=poppler_path,
    )


def extract_text_from_file_bytes(
    filename: str,
    data: bytes,
    *,
    ocr_lang: str = "rus+eng",
    ocr_max_pages: int = 10,
    tesseract_cmd: Optional[str] = None,
    poppler_path: Optional[str] = None,
) -> str:
    """
    Универсальная функция под Telegram-байты:
    - .txt/.md/.csv/.json -> decode utf-8
    - .docx -> python-docx
    - .pdf -> auto (обычный текст, иначе OCR)
    """
    name = (filename or "").lower().strip()

    if name.endswith((".txt", ".md", ".csv", ".json")):
        return extract_text_from_txt_bytes(data)

    if name.endswith(".docx"):
        return extract_text_from_docx_bytes(data)

    if name.endswith(".pdf"):
        return extract_text_pdf_auto(
            pdf_data=data,
            lang=ocr_lang,
            max_pages=ocr_max_pages,
            tesseract_cmd=tesseract_cmd,
            poppler_path=poppler_path,
        )

    raise ValueError(f"Unsupported file type: {filename}")


# Загрузка данных на Google Sheets
def upload_site_data_to_google_sheet(data: dict):
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]

    creds = Credentials.from_service_account_file(
        _google_service_account_path(),
        scopes=scopes,
    )

    gc = gspread.authorize(creds)

    sheet = gc.open_by_key(
        GOOGLE_SHEET_ID
    ).worksheet(
        GOOGLE_SHEET_NAME
    )

    headers = sheet.row_values(1)
    if not headers:
        raise ValueError(
            "В листе «Камеры» пустая первая строка: задайте заголовки столбцов "
            "или поправьте GOOGLE_SHEET_NAME."
        )
    row = [_sheet_cell_for_header(h, data) for h in headers]

    for h in headers:
        if _json_key_for_sheet_header(h) == "преимущества" and not _sheet_cell_for_header(
            h, data
        ).strip():
            logger.warning(
                "Google Sheets: пустая колонка «%s» — проверьте промпт SITE_ASSISTANT "
                "и заголовок в строке 1 листа",
                h,
            )

    sheet.append_row(
        row,
        value_input_option="USER_ENTERED"
    )


async def openai_call(fn, *args, **kwargs):
    return await asyncio.to_thread(fn, *args, **kwargs)


def _parse_assistant_json_object(raw: str) -> dict:
    s = raw.strip()
    if s.startswith("```"):
        nl = s.find("\n")
        if nl != -1:
            s = s[nl + 1 :]
        if s.rstrip().endswith("```"):
            s = s.rstrip()[:-3].rstrip()
    data = json.loads(s)
    if not isinstance(data, dict):
        raise ValueError("Ответ ассистента должен быть JSON-объектом")
    return normalize_assistant_fields(data)


# Формирование описаний для сайта и для каталога
async def run_assistant_once(assistant_id: str, prompt: str) -> str:
    thread = await openai_call(client.beta.threads.create)

    await openai_call(
        client.beta.threads.messages.create,
        thread_id=thread.id,
        role="user",
        content=prompt
    )

    run = await openai_call(
        client.beta.threads.runs.create,
        thread_id=thread.id,
        assistant_id=assistant_id
    )

    while run.status in ("queued", "in_progress", "cancelling"):
        await asyncio.sleep(1)

        run = await openai_call(
            client.beta.threads.runs.retrieve,
            thread_id=thread.id,
            run_id=run.id
        )

    if run.status != "completed":
        raise RuntimeError(f"Assistant run завершился со статусом: {run.status}")

    messages = await openai_call(
        client.beta.threads.messages.list,
        thread_id=thread.id,
        order="desc",
        limit=1
    )

    if not messages.data:
        return ""

    msg = messages.data[0]

    if not msg.content:
        return ""

    return msg.content[0].text.value


async def generate_catalog_info(text: str, filename: str) -> dict:
    prompt = f"""
Подготовь информацию для технического каталога на основе текста из файла.
Определи тип изделия и сформируй технические характеристики по правилам для этого типа
(как в твоей инструкции ассистента каталога).

Файл: {filename}

Текст:
{text}

{SITE_OUTPUT_JSON_HINT}

{PRODUCT_TITLE_FORMAT_HINT}

Дополнительно для каталога:
{{
  "тип_изделия": "...",
  "tech_specs_keys": ["Модель", "поле 2", ...],
  "tech_specs_variants": [{{ "Модель": "ITK-LWIR-AAA-BBB", "поле 2": "..." }}]
}}

тип_изделия — обязательно (строка 1 наименования).
Примени ПРАВИЛА ИЗМЕНЕНИЯ НАИМЕНОВАНИЙ из system instruction (ITK-LWIR-AAA-BBB и аналоги).
В tech_specs_keys: "Артикул" (ITK-код), "Модель" (заводское имя из PDF), остальные параметры.
В таблицу характеристик на сайте/в Sheets поле "Модель" не попадает — только в JSON для справки.
tech_specs_variants — по одному объекту на каждую модификацию; ключи только из tech_specs_keys.
Пустые неизвестные значения — "".
Для дюймов не используй ASCII-кавычку в значениях (ломает JSON): дюйм, inch или ″ (U+2033).
"""

    result_text = await run_assistant_once(
        assistant_id=CATALOG_ASSISTANT_ID,
        prompt=prompt,
    )

    data = _parse_assistant_json_object(result_text)
    # Не пересобираем название здесь — сохраняем ответ ассистента для catalog_last.json.
    return apply_site_output_format(data)


async def generate_site_info(
    text: str,
    filename: str,
    catalog: dict | None = None,
) -> dict:
    type_hint = ""
    if catalog and catalog.get("тип_изделия"):
        type_hint = (
            f"\nТип изделия (уже определён каталогом): {catalog['тип_изделия']}\n"
            "Учитывай тип при формулировке названия, описания и общих характеристик.\n"
        )
    prompt = f"""
Подготовь карточку товара для сайта на основе текста из файла.
{type_hint}
Файл: {filename}

Текст:
{text}

{SITE_OUTPUT_JSON_HINT}

{PRODUCT_TITLE_FORMAT_HINT}

Таблицу технических характеристик по модификациям не заполняй — её формирует каталог.
Название и ITK-код формирует каталог по правилам переименования; сайт не меняет артикул.
Скрипт соберёт итоговый текст карточки в формате:

{SITE_CARD_SECTION_TITLE}
[значение]

{SITE_CARD_SECTION_DESC}
[1–2 абзаца]

{SITE_CARD_SECTION_PROS}

[пункты, каждый с новой строки]

{SITE_CARD_SECTION_FEATURES}
[структурированный список]
"""

    result_text = await run_assistant_once(
        assistant_id=SITE_ASSISTANT_ID,
        prompt=prompt,
    )

    data = _parse_assistant_json_object(result_text)
    if catalog:
        data["название"] = resolve_product_title(
            normalize_assistant_fields(catalog), data
        )
    return apply_site_output_format(data)

client = OpenAI(api_key=OPENAI_API_KEY)

ASSISTANT_TEXT_MAX_CHARS = 12000
INDEX_TEXT_MAX_CHARS = 80000


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "👋 Product Manager — две роли:\n\n"
        "📎 Технологическая — отправьте PDF или DOCX:\n"
        "OCR → очистка → Chroma → каталог → сайт → Google Sheets\n\n"
        "💬 Пользовательская — текстовый вопрос по загруженным продуктам (RAG).",
    )


async def handle_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Пользовательская роль: вопросы по проиндексированным даташитам."""
    user_message = (update.message.text or "").strip()
    if not user_message:
        return

    status_msg = await update.message.reply_text("Ищу в базе продуктов…")
    chat_id = update.effective_chat.id

    try:
        response = await answer_product_question(user_message)
        await safe_edit_status(
            status_msg,
            "✅ Готово.",
            bot=context.bot,
            chat_id=chat_id,
        )
        await safe_send_text(context.bot, chat_id, response)

    except Exception:
        logger.exception("RAG: ошибка ответа на вопрос")
        await safe_send_text(
            context.bot,
            chat_id,
            "Ошибка при обработке вопроса. Попробуйте позже.",
        )

# OCR функция
async def handle_document(update: Update, context: ContextTypes.DEFAULT_TYPE):
    doc = update.message.document

    status_msg = await update.message.reply_text(
        f"📎 Получил файл: {doc.file_name}\nИзвлекаю текст…"
    )

    try:
        tg_file = await context.bot.get_file(doc.file_id)
        file_bytes = await tg_file.download_as_bytearray()

        filename = (doc.file_name or "").lower()

        chat_id = update.effective_chat.id

        if filename.endswith(".pdf"):
            text = await asyncio.to_thread(
                extract_text_pdf_auto,
                bytes(file_bytes),
                lang="rus+eng",
                max_pages=10,
                poppler_path=POPPLER_PATH,
            )
        else:
            text = await asyncio.to_thread(
                extract_text_from_file_bytes,
                doc.file_name,
                bytes(file_bytes),
            )

        if not text.strip():
            await safe_edit_status(
                status_msg,
                "❌ Не удалось извлечь текст.\n"
                "Если это скан — попробуй PDF с лучшим качеством.",
                bot=context.bot,
                chat_id=chat_id,
            )
            return

        clean = clean_text(text)
        index_text = clean
        if len(index_text) > INDEX_TEXT_MAX_CHARS:
            index_text = index_text[:INDEX_TEXT_MAX_CHARS] + "\n\n[...обрезано для индекса...]"

        assistant_text = clean
        if len(assistant_text) > ASSISTANT_TEXT_MAX_CHARS:
            assistant_text = assistant_text[:ASSISTANT_TEXT_MAX_CHARS] + "\n\n[...обрезано...]"

        await safe_edit_status(
            status_msg,
            "✅ Текст распознан и очищен.\n"
            "Запускаю обработку:\n"
            "• каталог\n"
            "• сайт\n"
            "• ChromaDB\n"
            "• Google Sheets",
            bot=context.bot,
            chat_id=chat_id,
        )

        catalog_data = await generate_catalog_info(
            text=assistant_text,
            filename=doc.file_name,
        )

        site_result = await generate_site_info(
            text=assistant_text,
            filename=doc.file_name,
            catalog=catalog_data,
        )

        sheet_data = merge_site_with_catalog(site_result, catalog_data)
        dump_catalog_response(doc.file_name or "document", sheet_data)

        document_id = f"tg_{doc.file_id}"
        chunk_count = await asyncio.to_thread(
            index_product_document,
            index_text,
            document_id=document_id,
            filename=doc.file_name or "",
            sheet_data=sheet_data,
        )
        logger.info("Indexed %s chunks for %s", chunk_count, document_id)

        sheet_ok = False
        try:
            await asyncio.to_thread(upload_site_data_to_google_sheet, sheet_data)
            sheet_ok = True
        except Exception:
            logger.exception("Google Sheets: ошибка записи")

        index_line = (
            f"Проиндексировано фрагментов в Chroma: {chunk_count}.\n"
            if chunk_count
            else "⚠️ В Chroma ничего не записано (пустой текст после очистки).\n"
        )
        if sheet_ok:
            await safe_edit_status(
                status_msg,
                "✅ Обработка завершена.\n"
                f"{index_line}"
                "Данные загружены в Google Sheets.\n"
                "Можно задавать вопросы по этому продукту текстом в чат.",
                bot=context.bot,
                chat_id=chat_id,
            )
        else:
            await safe_edit_status(
                status_msg,
                "⚠️ Каталог готов, но строка в Google Sheets не записалась.\n"
                f"{index_line}"
                "Проверьте JSON ключа, вкладку «Камеры», доступ сервисного аккаунта к таблице и логи.",
                bot=context.bot,
                chat_id=chat_id,
            )

        catalog_message = catalog_text_for_user(sheet_data)
        await safe_send_text(context.bot, chat_id, catalog_message)

    except Exception:
        logger.exception("Ошибка обработки файла")
        chat_id = update.effective_chat.id
        await safe_edit_status(
            status_msg,
            "❌ Ошибка при обработке файла.",
            bot=context.bot,
            chat_id=chat_id,
        )

# Запуск бота
def main():
    app = build_telegram_application()
    
    app.add_handler(CommandHandler("start", start)) # Добавляем обработчик команды /start
    app.add_handler(MessageHandler(filters.Document.ALL, handle_document))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_message)) # Добавляем обработчик всех текстовых сообщений, кроме комманд

    print("✅ Бот запущен!") # Выводим сообщение о запуске бота в консоль
    app.run_polling() # Запускаем бесконечный цикл ожидания событий (polling)

if __name__ == "__main__": # Запускаем функцию main, если скрипт исполняется как основной
    main()
