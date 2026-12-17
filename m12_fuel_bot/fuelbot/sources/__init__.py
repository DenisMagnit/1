"""Источники данных об АЗС.

Подключены: ГдеБенз (народные отметки: наличие, очереди, лимиты) и Лукойл (ассортимент,
неработающие АЗС). Почему нет Яндекс Заправок, Татнефти и Газпромнефти — см. README.
"""
from __future__ import annotations

import httpx

from .base import Source

ALL_SOURCES = ("gdebenz", "lukoil")


def build_sources(client: httpx.AsyncClient, settings) -> list[Source]:
    from .gdebenz import GdebenzSource
    from .lukoil import LukoilSource

    classes = [GdebenzSource, LukoilSource]
    enabled = getattr(settings, "enabled_sources", None)
    if enabled is None:
        enabled = set(ALL_SOURCES)
    return [cls(client, settings) for cls in classes if cls.name in enabled]
