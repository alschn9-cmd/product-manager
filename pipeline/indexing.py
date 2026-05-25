"""Технологическая роль: индексация даташита в ChromaDB."""

from __future__ import annotations

import logging
from datetime import datetime, timezone
from typing import Any

from vector_store import VectorStore

logger = logging.getLogger(__name__)

PRODUCTS_COLLECTION = "products"
CHROMA_PERSIST_DIR = "./chroma_db"

_vector_store: VectorStore | None = None


def get_products_vector_store() -> VectorStore:
    global _vector_store
    if _vector_store is None:
        _vector_store = VectorStore(
            collection_name=PRODUCTS_COLLECTION,
            persist_directory=CHROMA_PERSIST_DIR,
        )
    return _vector_store


def _extract_itk_from_sheet_data(sheet_data: dict) -> str:
    """ITK-код из merged карточки для metadata."""
    title = (sheet_data.get("название") or "").strip()
    for line in title.split("\n"):
        line = line.strip()
        if line.upper().startswith("ITK-"):
            return line
    variants = sheet_data.get("tech_specs_variants") or []
    if isinstance(variants, list):
        for row in variants:
            if not isinstance(row, dict):
                continue
            for key in ("Артикул", "артикул", "SKU", "sku"):
                val = str(row.get(key, "")).strip()
                if val.upper().startswith("ITK-"):
                    return val
    return ""


def index_product_document(
    clean_text: str,
    *,
    document_id: str,
    filename: str,
    sheet_data: dict | None = None,
) -> int:
    """
    Чанки + embeddings → коллекция products.

    Returns:
        число чанков (0 если текст пустой)
    """
    meta: dict[str, Any] = {
        "filename": filename or "",
        "ingested_at": datetime.now(timezone.utc).isoformat(),
    }
    if sheet_data:
        meta["product_type"] = str(
            sheet_data.get("тип_изделия") or sheet_data.get("product_type") or ""
        ).strip()
        itk = _extract_itk_from_sheet_data(sheet_data)
        if itk:
            meta["itk_code"] = itk
        title = (sheet_data.get("название") or "").strip()
        if title:
            meta["product_title"] = title[:500]

    store = get_products_vector_store()
    count = store.add_document(
        clean_text,
        document_id=document_id,
        metadata=meta,
        replace=True,
    )
    logger.info(
        "Chroma index: document_id=%s chunks=%s collection=%s",
        document_id,
        count,
        PRODUCTS_COLLECTION,
    )
    return count
