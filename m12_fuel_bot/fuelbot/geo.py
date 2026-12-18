"""Геометрия: расстояния и привязка точки к трассе (км, удаление, сторона)."""
from __future__ import annotations

import bisect
import json
import math
from dataclasses import dataclass
from pathlib import Path

EARTH_R_M = 6_371_000.0


def haversine_m(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp = p2 - p1
    dl = math.radians(lon2 - lon1)
    a = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return 2 * EARTH_R_M * math.asin(min(1.0, math.sqrt(a)))


@dataclass(frozen=True)
class Projection:
    km: float          # километр трассы (от начала полилинии)
    offset_m: float    # расстояние от точки до оси трассы
    side: int          # +1 — слева от направления «вперёд» (рост км), -1 — справа, 0 — на оси

    def side_for(self, direction: int) -> int:
        """Сторона относительно направления движения: +1 — справа (по ходу), -1 — слева (встречка)."""
        if self.side == 0 or direction == 0:
            return 0
        # Движение «вперёд» (direction=+1): справа = side -1. Движение «назад»: справа = side +1.
        return -self.side * direction


@dataclass(frozen=True)
class Place:
    km: float
    name: str


class Route:
    """Полилиния трассы с накопленным километражом и быстрым поиском ближайшего отрезка."""

    def __init__(self, points: list[tuple[float, float]], name: str = "М-12",
                 places: list[Place] | None = None, km_offset: float = 0.0,
                 forward_label: str = "на восток", backward_label: str = "на Москву",
                 junctions: list[float] | None = None,
                 km_marks: list[tuple[float, float]] | None = None,
                 divided_until_km: float | None = None,
                 origin: str | None = None, destination: str | None = None):
        if len(points) < 2:
            raise ValueError("route needs at least 2 points")
        self.name = name
        self.points = points
        self.km_offset = km_offset
        self.forward_label = forward_label
        self.backward_label = backward_label
        self.places = sorted(places or [], key=lambda p: p.km)
        self._place_kms = [p.km for p in self.places]
        self.junctions = sorted(junctions or [])  # км развязок (съездов)
        # Пары (км по полилинии, км по столбам) для показа «как на знаках».
        self.km_marks = sorted((float(a), float(b)) for a, b in (km_marks or []))
        # До какого км трасса с разделительной полосой (М-12); дальше — обычная дорога.
        self.divided_until_km = divided_until_km
        self.origin = origin
        self.destination = destination
        lat0 = sum(p[0] for p in points) / len(points)
        self._kx = math.cos(math.radians(lat0)) * 111_320.0  # м на градус долготы
        self._ky = 110_574.0                                 # м на градус широты
        self._xy = [(lon * self._kx, lat * self._ky) for lat, lon in points]
        cum = [0.0]
        for (a_lat, a_lon), (b_lat, b_lon) in zip(points, points[1:]):
            cum.append(cum[-1] + haversine_m(a_lat, a_lon, b_lat, b_lon))
        self._cum_m = cum
        self.length_km = cum[-1] / 1000.0
        # Грубая сетка для ускорения поиска (ячейки ~10 км).
        self._cell = 10_000.0
        grid: dict[tuple[int, int], list[int]] = {}
        for i in range(len(points) - 1):
            (x1, y1), (x2, y2) = self._xy[i], self._xy[i + 1]
            for cx in range(int(min(x1, x2) // self._cell), int(max(x1, x2) // self._cell) + 1):
                for cy in range(int(min(y1, y2) // self._cell), int(max(y1, y2) // self._cell) + 1):
                    grid.setdefault((cx, cy), []).append(i)
        self._grid = grid

    # --- загрузка ---------------------------------------------------------
    @classmethod
    def load(cls, path: str | Path) -> "Route":
        data = json.loads(Path(path).read_text(encoding="utf-8"))
        places = [Place(km=p["km"], name=p["name"]) for p in data.get("places", [])]
        return cls([tuple(p) for p in data["points"]], name=data.get("name", "М-12"),
                   places=places, km_offset=data.get("km_offset", 0.0),
                   forward_label=data.get("forward_label", "на восток"),
                   backward_label=data.get("backward_label", "на Москву"),
                   junctions=data.get("junctions"), km_marks=data.get("km_marks"),
                   divided_until_km=data.get("divided_until_km"),
                   origin=data.get("origin"), destination=data.get("destination"))

    # --- привязка ---------------------------------------------------------
    def _candidate_segments(self, x: float, y: float, radius_m: float) -> list[int]:
        r = int(radius_m // self._cell) + 1
        cx, cy = int(x // self._cell), int(y // self._cell)
        seen: set[int] = set()
        for dx in range(-r, r + 1):
            for dy in range(-r, r + 1):
                seen.update(self._grid.get((cx + dx, cy + dy), ()))
        return sorted(seen)

    def project(self, lat: float, lon: float, max_offset_m: float = 50_000.0) -> Projection | None:
        """Ближайшая точка трассы. None, если дальше max_offset_m."""
        x, y = lon * self._kx, lat * self._ky
        segs = self._candidate_segments(x, y, max_offset_m)
        if not segs:
            return None
        best = None
        for i in segs:
            (x1, y1), (x2, y2) = self._xy[i], self._xy[i + 1]
            dx, dy = x2 - x1, y2 - y1
            seg_len2 = dx * dx + dy * dy
            t = 0.0 if seg_len2 == 0 else max(0.0, min(1.0, ((x - x1) * dx + (y - y1) * dy) / seg_len2))
            px, py = x1 + t * dx, y1 + t * dy
            d2 = (x - px) ** 2 + (y - py) ** 2
            if best is None or d2 < best[0]:
                cross = dx * (y - y1) - dy * (x - x1)
                best = (d2, i, t, cross)
        d2, i, t, cross = best
        offset = math.sqrt(d2)
        if offset > max_offset_m:
            return None
        seg_m = self._cum_m[i + 1] - self._cum_m[i]
        km = (self._cum_m[i] + t * seg_m) / 1000.0
        side = 0 if offset < 1.0 else (1 if cross > 0 else -1)
        return Projection(km=km, offset_m=offset, side=side)

    def point_at_km(self, km: float) -> tuple[float, float]:
        m = max(0.0, min(self._cum_m[-1], km * 1000.0))
        i = max(0, min(len(self._cum_m) - 2, bisect.bisect_right(self._cum_m, m) - 1))
        seg = self._cum_m[i + 1] - self._cum_m[i]
        t = 0.0 if seg == 0 else (m - self._cum_m[i]) / seg
        (a_lat, a_lon), (b_lat, b_lon) = self.points[i], self.points[i + 1]
        return a_lat + t * (b_lat - a_lat), a_lon + t * (b_lon - a_lon)

    def is_divided(self, km: float) -> bool:
        """Магистраль с разделительной полосой: встречную сторону не пересечь, съезды — по развязкам."""
        return self.divided_until_km is None or km <= self.divided_until_km + 0.5

    def end_name(self, direction: int) -> str | None:
        return self.destination if direction > 0 else self.origin

    def nearest_junction_km(self, km: float) -> float | None:
        if not self.junctions:
            return None
        i = bisect.bisect_left(self.junctions, km)
        cands = [self.junctions[j] for j in (i - 1, i) if 0 <= j < len(self.junctions)]
        return min(cands, key=lambda j: abs(j - km))

    def sign_km(self, km: float) -> int | None:
        """Километр по придорожным столбам, если рядом (±30 км) есть надёжная привязка, иначе None."""
        marks = self.km_marks
        if not marks:
            return None
        i = bisect.bisect_right([m[0] for m in marks], km) - 1
        cands = [marks[j] for j in (i, i + 1) if 0 <= j < len(marks)]
        near = min(cands, key=lambda m: abs(m[0] - km))
        if abs(near[0] - km) > 30:
            return None
        if 0 <= i < len(marks) - 1:
            (a, sa), (b, sb) = marks[i], marks[i + 1]
            # Внутри согласованного участка (сдвиг не меняется) — интерполируем.
            if b > a and abs((sb - sa) - (b - a)) <= 2 and a <= km <= b:
                return int(round(sa + (km - a) * (sb - sa) / (b - a)))
        return int(round(km + near[1] - near[0]))

    def km_label(self, km: float) -> str:
        """Км от начала маршрута по карте (у МКАД). Придорожные столбы на М-12 нумеруются
        по участкам и расходятся с этим счётом на десятки км, поэтому их не смешиваем."""
        return f"км {int(round(km + self.km_offset))}"

    def place_near(self, km: float, max_dist_km: float = 40.0) -> str | None:
        """Ближайший населённый пункт по километражу."""
        if not self.places:
            return None
        i = bisect.bisect_left(self._place_kms, km)
        best = None
        for j in (i - 1, i):
            if 0 <= j < len(self.places):
                d = abs(self.places[j].km - km)
                if best is None or d < best[0]:
                    best = (d, self.places[j])
        if best and best[0] <= max_dist_km:
            return best[1].name
        return None

    def bbox_tiles(self, km_from: float, km_to: float, step_km: float = 40.0,
                   pad_km: float = 6.0) -> list[tuple[float, float, float, float]]:
        """Прямоугольники (south, west, north, east), покрывающие участок трассы с запасом."""
        lo, hi = sorted((max(0.0, km_from), min(self.length_km, km_to)))
        tiles = []
        k = lo
        while k < hi or not tiles:
            k2 = min(hi, k + step_km)
            lats, lons = [], []
            steps = max(2, int((k2 - k) / 2) + 1)
            for s in range(steps + 1):
                la, lo_ = self.point_at_km(k + (k2 - k) * s / steps)
                lats.append(la)
                lons.append(lo_)
            dlat = pad_km / 111.0
            dlon = pad_km / (111.0 * math.cos(math.radians(sum(lats) / len(lats))))
            tiles.append((min(lats) - dlat, min(lons) - dlon, max(lats) + dlat, max(lons) + dlon))
            if k2 >= hi:
                break
            k = k2
        return tiles
