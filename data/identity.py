"""Ключи сопоставления товара: код, затем артикул, штрихкод, наименование."""

from __future__ import annotations

from typing import Dict, Iterable, Tuple

import pandas as pd

from utils.helpers import normalize_text, safe_str


def _part(value) -> str:
    return normalize_text(value)


def identity_parts(row) -> Tuple[str, str, str, str]:
    """(code, article, barcode, name) в нормализованном виде."""
    get = row.get if hasattr(row, "get") else lambda k, d="": row[k] if k in row else d
    return (
        _part(get("code", "")),
        _part(get("article", "")),
        _part(get("barcode", "")),
        _part(get("name", "")),
    )


def identity_key(row) -> str:
    """Основной ключ: код, иначе артикул, иначе штрихкод, иначе наименование."""
    for part in identity_parts(row):
        if part:
            return part
    return ""


def display_article(row) -> str:
    """Значение колонки «Артикул»: артикул, если есть, иначе то, что ушло в sku."""
    get = row.get if hasattr(row, "get") else lambda k, d="": row[k] if k in row else d
    return safe_str(get("article", "")).strip() or safe_str(get("sku", "")).strip()


def display_code(row) -> str:
    get = row.get if hasattr(row, "get") else lambda k, d="": row[k] if k in row else d
    return safe_str(get("code", "")).strip()


def build_identity_alias_map(frames: Iterable[pd.DataFrame]) -> Dict[str, str]:
    """
    Объединяет все идентификаторы одного товара (код/артикул/штрихкод/имя).
    Канонический ключ компонента — код, если он встречался, иначе любой другой.
    """
    parent: Dict[str, str] = {}
    codes: set[str] = set()

    def find(a: str) -> str:
        parent.setdefault(a, a)
        while parent[a] != a:
            parent[a] = parent[parent[a]]
            a = parent[a]
        return a

    def union(a: str, b: str) -> None:
        if not a or not b:
            return
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[rb] = ra

    for frame in frames:
        if frame is None or frame.empty:
            continue
        for rec in frame.to_dict("records"):
            parts = [p for p in identity_parts(rec) if p]
            if not parts:
                continue
            code = identity_parts(rec)[0]
            if code:
                codes.add(code)
            head = parts[0]
            for p in parts[1:]:
                union(head, p)

    canonical: Dict[str, str] = {}
    components: Dict[str, list[str]] = {}
    for key in list(parent.keys()):
        components.setdefault(find(key), []).append(key)

    for root, members in components.items():
        # Предпочитаем код, затем более короткий устойчивый ключ без префиксов.
        chosen = next((m for m in members if m in codes), None)
        if not chosen:
            chosen = sorted(members, key=lambda x: (len(x), x))[0]
        for m in members:
            canonical[m] = chosen
    return canonical


def remap_sku_keys(frame: pd.DataFrame, alias: Dict[str, str]) -> pd.DataFrame:
    """Проставляет sku_key по карте идентичности."""
    if frame is None or frame.empty:
        return frame
    out = frame.copy()

    def remap(row) -> str:
        for part in identity_parts(row):
            if part and part in alias:
                return alias[part]
        return identity_key(row)

    out["sku_key"] = out.apply(remap, axis=1)
    return out
