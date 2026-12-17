"""Трекер поездки: пробег по точкам геолокации, направление, скорость, оценка позиции без связи."""
from __future__ import annotations

from dataclasses import asdict, dataclass, field

from .geo import Route, haversine_m

ON_ROUTE_M = 1500.0       # ближе — считаем, что едем по трассе
TORTUOSITY = 1.2          # поправка «по прямой → по дороге» вне трассы
JITTER_KM = 0.03          # меньше — шум GPS
MAX_SPEED_KMH = 200.0     # выше — выброс геолокации
SPEED_WINDOW_S = 20 * 60  # окно усреднения скорости
DR_MIN_AGE_S = 5 * 60     # с какого «молчания» включаем оценку позиции
DR_MAX_AGE_S = 4 * 3600   # дальше не экстраполируем


@dataclass
class TrackPoint:
    ts: float
    lat: float
    lon: float
    km: float | None = None
    offset_m: float | None = None
    accuracy_m: float | None = None


@dataclass
class Position:
    lat: float
    lon: float
    km: float | None
    offset_m: float | None
    ts: float
    estimated: bool = False
    age_s: float = 0.0
    extra_km: float = 0.0       # пробег «по оценке» после последней реальной точки


@dataclass
class Tracker:
    points: list[TrackPoint] = field(default_factory=list)
    direction: int = 0              # +1 — рост км (от Москвы), -1 — к Москве, 0 — неизвестно
    manual_direction: int = 0
    speed_kmh: float | None = None
    moving_km: list[tuple[float, float]] = field(default_factory=list)  # (ts, км) для скорости

    @property
    def effective_direction(self) -> int:
        return self.manual_direction or self.direction

    @property
    def last(self) -> TrackPoint | None:
        return self.points[-1] if self.points else None

    def update(self, route: Route, ts: float, lat: float, lon: float,
               accuracy_m: float | None = None) -> float:
        """Добавляет точку, возвращает пройденные километры с прошлой точки."""
        proj = route.project(lat, lon, max_offset_m=50_000)
        p = TrackPoint(ts=ts, lat=lat, lon=lon, km=proj.km if proj else None,
                       offset_m=proj.offset_m if proj else None, accuracy_m=accuracy_m)
        prev = self.last
        dist = 0.0
        if prev is not None:
            dt = ts - prev.ts
            if dt <= 0:
                return 0.0
            straight_km = haversine_m(prev.lat, prev.lon, lat, lon) / 1000.0
            if (p.km is not None and prev.km is not None and p.offset_m < ON_ROUTE_M
                    and prev.offset_m < ON_ROUTE_M):
                along = abs(p.km - prev.km)
                # По трассе точнее считать по километражу (точки редкие — прямая срезает изгибы).
                dist = along if along <= straight_km * 1.6 + 1.0 else straight_km * TORTUOSITY
            else:
                dist = straight_km * TORTUOSITY
            if dist < JITTER_KM:
                # Стоим на месте: точку не добавляем, чтобы шум не накапливался в пробеге.
                prev.ts = ts
                self._update_speed(ts, 0.0)
                return 0.0
            if dt > 0 and dist / (dt / 3600.0) > MAX_SPEED_KMH and dt < 600:
                return 0.0  # выброс
            self._update_direction(p)
        self.points.append(p)
        self.points = self.points[-60:]
        self._update_speed(ts, dist)
        return dist

    def _update_direction(self, p: TrackPoint) -> None:
        if p.km is None or p.offset_m is None or p.offset_m > ON_ROUTE_M:
            return
        # Сравниваем с точкой не ближе 1 км назад, чтобы не путаться в шуме.
        for q in reversed(self.points):
            if q.km is None or q.offset_m is None or q.offset_m > ON_ROUTE_M:
                continue
            if abs(p.km - q.km) >= 1.0:
                self.direction = 1 if p.km > q.km else -1
                return

    def _update_speed(self, ts: float, dist: float) -> None:
        total = (self.moving_km[-1][1] if self.moving_km else 0.0) + dist
        self.moving_km.append((ts, total))
        cutoff = ts - SPEED_WINDOW_S
        while len(self.moving_km) > 2 and self.moving_km[1][0] < cutoff:
            self.moving_km.pop(0)
        (t0, k0), (t1, k1) = self.moving_km[0], self.moving_km[-1]
        if t1 - t0 >= 120:
            self.speed_kmh = (k1 - k0) / ((t1 - t0) / 3600.0)

    def position(self, route: Route, now: float) -> Position | None:
        """Последняя известная позиция; если связь пропала, а мы ехали по трассе — оценка."""
        p = self.last
        if p is None:
            return None
        age = max(0.0, now - p.ts)
        pos = Position(lat=p.lat, lon=p.lon, km=p.km, offset_m=p.offset_m, ts=p.ts, age_s=age)
        d = self.effective_direction
        v = self.speed_kmh or 0.0
        if (DR_MIN_AGE_S <= age <= DR_MAX_AGE_S and d != 0 and v >= 30 and p.km is not None
                and p.offset_m is not None and p.offset_m < ON_ROUTE_M):
            extra = min(v, 130.0) * age / 3600.0
            km = max(0.0, min(route.length_km, p.km + d * extra))
            extra = abs(km - p.km)
            lat, lon = route.point_at_km(km)
            pos = Position(lat=lat, lon=lon, km=km, offset_m=0.0, ts=p.ts, estimated=True,
                           age_s=age, extra_km=extra)
        return pos

    # --- сериализация ------------------------------------------------------
    def to_dict(self) -> dict:
        return {
            "points": [asdict(p) for p in self.points[-30:]],
            "direction": self.direction,
            "manual_direction": self.manual_direction,
            "speed_kmh": self.speed_kmh,
            "moving_km": self.moving_km[-40:],
        }

    @classmethod
    def from_dict(cls, d: dict | None) -> "Tracker":
        if not d:
            return cls()
        return cls(points=[TrackPoint(**p) for p in d.get("points", [])],
                   direction=d.get("direction", 0), manual_direction=d.get("manual_direction", 0),
                   speed_kmh=d.get("speed_kmh"),
                   moving_km=[tuple(x) for x in d.get("moving_km", [])])
