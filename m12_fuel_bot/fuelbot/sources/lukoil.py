"""Лукойл (auto.lukoil.ru): список АЗС, ассортимент и признак «АЗС не работает».

Наличие топлива «прямо сейчас» и цены сайт не публикует — только ассортимент.
"""
from __future__ import annotations

import time

from ..models import Avail, FuelReport, StationReport
from .base import BBox, Source

BASE = "https://auto.lukoil.ru"
DISABLED = {6, 7}           # так сайт помечает неработающие АЗС (серая иконка)
LIST_TTL_S = 3 * 3600
DETAILS_TTL_S = 24 * 3600
BATCH = 20


class LukoilSource(Source):
    name = "lukoil"
    title = "Лукойл"
    min_interval_s = 3 * 3600
    tile_step_km = 120.0
    request_delay_s = 1.0

    def __init__(self, client, settings=None):
        super().__init__(client, settings)
        self._list: list[dict] = []
        self._list_ts = 0.0
        self._details: dict[int, tuple[float, dict]] = {}

    async def _stations(self) -> list[dict]:
        if not self._list or time.time() - self._list_ts > LIST_TTL_S:
            data = await self.get_json(f"{BASE}/api/cartography/GetSearchObjects",
                                       params={"form": "gasStation"},
                                       headers={"X-Requested-With": "XMLHttpRequest"})
            self._list = data.get("GasStations", [])
            self._list_ts = time.time()
        return self._list

    async def _load_details(self, ids: list[int]) -> None:
        need = [i for i in ids if i not in self._details
                or time.time() - self._details[i][0] > DETAILS_TTL_S]
        for k in range(0, len(need), BATCH):
            chunk = need[k:k + BATCH]
            params = [("ids", f"gasStation{i}") for i in chunk] + [("lng", "RU")]
            data = await self.get_json(f"{BASE}/api/cartography/GetObjects", params=params,
                                       headers={"X-Requested-With": "XMLHttpRequest"})
            now = time.time()
            for obj in data or []:
                gs = obj.get("GasStation") or {}
                if gs.get("GasStationId") is not None:
                    self._details[gs["GasStationId"]] = (now, obj)

    async def fetch_bbox(self, bbox: BBox) -> list[StationReport]:
        s, w, n, e = bbox
        inside = [g for g in await self._stations()
                  if s <= g.get("Latitude", 0) <= n and w <= g.get("Longitude", 0) <= e]
        await self._load_details([g["GasStationId"] for g in inside])
        out = []
        for g in inside:
            gid = g["GasStationId"]
            obj = self._details.get(gid, (0, {}))[1]
            det = obj.get("GasStation") or {}
            fuels = []
            for f in obj.get("Fuels") or []:
                name = (f.get("Name") or "").strip()
                if not name:
                    continue
                price = f.get("Price") or None
                fuels.append(FuelReport(name, Avail.UNKNOWN, float(price) if price else None))
            status = det.get("GasStationStatus", g.get("GasStationStatus"))
            out.append(StationReport(
                source="lukoil", source_id=str(gid), lat=g["Latitude"], lon=g["Longitude"],
                brand="lukoil", name=g.get("DisplayName"),
                address=det.get("Address") or ", ".join(x for x in (g.get("City"), g.get("Street")) if x),
                fuels=fuels, assortment_only=True,
                is_open=False if status in DISABLED else None,
                note="по данным Лукойла не работает" if status in DISABLED else None))
        return out
