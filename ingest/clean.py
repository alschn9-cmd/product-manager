"""Очистка текста после OCR / извлечения из PDF."""

from __future__ import annotations

import re


def clean_text(text: str) -> str:
    """
    Нормализация текста даташита перед чанкингом и ассистентами.
    """
    if not text:
        return ""

    t = text.replace("\r\n", "\n").replace("\r", "\n")

    # Единые символы микрометра и тире
    t = t.replace("µm", "μm").replace("um", "μm")
    t = t.replace("\u00a0", " ")
    t = t.replace("–", "-").replace("—", "-")

    # Убрать маркеры страниц OCR вида [Page 1]
    t = re.sub(r"\[Page\s+\d+\]\s*\n?", "", t, flags=re.IGNORECASE)

    # Схлопнуть пробелы в строках, сохранить абзацы
    lines: list[str] = []
    for line in t.split("\n"):
        line = re.sub(r"[ \t]+", " ", line).strip()
        lines.append(line)

    t = "\n".join(lines)
    t = re.sub(r"\n{3,}", "\n\n", t)

    return t.strip()
