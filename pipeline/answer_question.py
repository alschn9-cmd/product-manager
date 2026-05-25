"""Пользовательская роль: ответы по проиндексированным продуктам (RAG)."""

from __future__ import annotations

import asyncio
import logging
from typing import Any

from rag_pipeline import RAGPipeline

logger = logging.getLogger(__name__)

_rag_pipeline: RAGPipeline | None = None


def get_rag_pipeline() -> RAGPipeline:
    global _rag_pipeline
    if _rag_pipeline is None:
        _rag_pipeline = RAGPipeline(
            collection_name="products",
            cache_db_path="rag_cache.db",
            auto_load_file=False,
            persist_directory="./chroma_db",
        )
    return _rag_pipeline


def _format_answer(result: dict[str, Any]) -> str:
    answer = (result.get("answer") or "").strip()
    if not answer:
        return "Не удалось сформировать ответ. Попробуйте переформулировать вопрос."

    parts = [answer]
    if result.get("from_cache"):
        parts.append("\n\n_(из кеша)_")

    docs = result.get("context_docs") or []
    sources: list[str] = []
    for doc in docs:
        # Из кеша context — список строк; из поиска — dict с metadata
        if isinstance(doc, str):
            continue
        if not isinstance(doc, dict):
            continue
        meta = doc.get("metadata") or {}
        if not isinstance(meta, dict):
            meta = {}
        name = meta.get("filename") or meta.get("product_title") or ""
        itk = meta.get("itk_code") or ""
        label = itk or name
        if label and label not in sources:
            sources.append(str(label))
    if sources:
        parts.append("\n\nИсточники: " + ", ".join(sources[:5]))

    count = result.get("indexed_products")
    if count is not None and count == 0:
        return (
            "В базе знаний пока нет проиндексированных даташитов.\n"
            "Загрузите PDF или DOCX — после обработки можно задавать вопросы по продуктам."
        )

    return "".join(parts)


async def answer_product_question(
    user_query: str,
    *,
    use_cache: bool = True,
) -> str:
    """Асинхронная обёртка: RAG в thread pool (блокирующие API/embeddings)."""
    pipeline = get_rag_pipeline()
    stats = pipeline.vector_store.get_collection_stats()
    if stats.get("count", 0) == 0:
        return _format_answer({"answer": "", "indexed_products": 0})

    result = await asyncio.to_thread(
        pipeline.query,
        user_query,
        use_cache,
    )
    return _format_answer(result)
