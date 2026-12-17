"""Базовый класс источника данных об АЗС."""
from __future__ import annotations

import asyncio
import logging
import time
from abc import ABC

import httpx

from ..models import StationReport

log = logging.getLogger(__name__)

BBox = tuple[float, float, float, float]  # south, west, north, east


class SourceError(Exception):
    pass


class Source(ABC):
    name: str = "base"
    title: str = "источник"
    min_interval_s: int = 600     # как часто можно перезапрашивать один и тот же участок
    tile_step_km: float = 40.0    # размер участка трассы на один запрос
    request_delay_s: float = 1.0  # пауза между запросами к одному сайту
    max_ahead_km: float | None = None  # дальше вперёд не запрашиваем (для быстро устаревающих данных)

    def __init__(self, client: httpx.AsyncClient, settings=None):
        self.client = client
        self.settings = settings
        self.last_ok: float | None = None
        self.last_error: str | None = None
        self.last_count: int = 0
        self._lock = asyncio.Lock()
        self._last_request = 0.0

    async def _pace(self) -> None:
        wait = self._last_request + self.request_delay_s - time.monotonic()
        if wait > 0:
            await asyncio.sleep(wait)
        self._last_request = time.monotonic()

    async def get_json(self, url: str, **kw):
        await self._pace()
        r = await self.client.get(url, **kw)
        if r.status_code != 200:
            raise SourceError(f"{self.name}: HTTP {r.status_code} {url}")
        return r.json()

    async def post_json(self, url: str, **kw):
        await self._pace()
        r = await self.client.post(url, **kw)
        if r.status_code != 200:
            raise SourceError(f"{self.name}: HTTP {r.status_code} {url}")
        return r.json()

    async def fetch(self, route, km_from: float, km_to: float) -> list[StationReport]:
        """Обёртка с учётом ошибок и статистики: АЗС на участке трассы."""
        async with self._lock:
            try:
                res = await self.fetch_segment(route, km_from, km_to)
            except Exception as e:  # noqa: BLE001 — один сломанный источник не должен ронять бота
                self.last_error = f"{type(e).__name__}: {e}"[:300]
                log.warning("source %s failed: %s", self.name, self.last_error)
                return []
            self.last_ok = time.time()
            self.last_error = None
            self.last_count = len(res)
            return res

    async def fetch_segment(self, route, km_from: float, km_to: float) -> list[StationReport]:
        out: list[StationReport] = []
        for bbox in route.bbox_tiles(km_from, km_to, step_km=self.tile_step_km):
            out.extend(await self.fetch_bbox(bbox))
        return out

    async def fetch_bbox(self, bbox: BBox) -> list[StationReport]:
        """АЗС внутри прямоугольника со статусами топлива."""
        raise NotImplementedError
