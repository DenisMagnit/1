"""Модель бака: расчётный остаток, запас хода, обучение расхода по заправкам."""
from __future__ import annotations

import re
from dataclasses import dataclass, field


@dataclass
class Car:
    tank_l: float = 50.0            # объём бака
    consumption_l100: float = 8.5   # расход на трассе, л/100 км
    reserve_l: float = 6.0          # неприкосновенный запас (не планируем ехать «на нём»)

    def validate(self) -> None:
        if not 10 <= self.tank_l <= 200:
            raise ValueError("Объём бака должен быть от 10 до 200 л")
        if not 2 <= self.consumption_l100 <= 40:
            raise ValueError("Расход должен быть от 2 до 40 л/100 км")
        if not 0 <= self.reserve_l < self.tank_l:
            raise ValueError("Резерв должен быть меньше объёма бака")


@dataclass
class FuelState:
    """Остаток считаем как: уровень на момент отметки минус расход за пройденное после неё."""
    level_l: float | None = None      # уровень на момент последней отметки
    level_odo_km: float = 0.0         # показание «одометра бота» в момент отметки
    odo_km: float = 0.0               # сколько бот насчитал всего
    # Для обучения расхода: одометр и литры с последней заправки «до полного».
    last_full_odo_km: float | None = None
    liters_since_full: float = 0.0
    learned_l100: float | None = None
    learned_samples: int = 0
    pending_full: dict | None = None   # данные для расчёта расхода, пока не знаем, сколько вошло
    history: list[dict] = field(default_factory=list)

    # --- текущий остаток ----------------------------------------------------
    def current_l(self, car: Car) -> float | None:
        if self.level_l is None:
            return None
        used = (self.odo_km - self.level_odo_km) * self.consumption(car) / 100.0
        return max(0.0, min(car.tank_l, self.level_l - used))

    def consumption(self, car: Car) -> float:
        """Расход для прогноза: заданный пользователем, уточнённый по фактическим заправкам."""
        if self.learned_l100 and self.learned_samples >= 1:
            w = min(0.7, 0.35 * self.learned_samples)  # чем больше заправок, тем больше доверия
            return (1 - w) * car.consumption_l100 + w * self.learned_l100
        return car.consumption_l100

    def range_km(self, car: Car, use_reserve: bool = False) -> float | None:
        cur = self.current_l(car)
        if cur is None:
            return None
        usable = cur if use_reserve else max(0.0, cur - car.reserve_l)
        return usable / self.consumption(car) * 100.0

    # --- события ------------------------------------------------------------
    def add_distance(self, km: float) -> None:
        if km > 0:
            self.odo_km += km

    def set_level(self, liters: float, car: Car) -> None:
        self.level_l = max(0.0, min(car.tank_l, liters))
        self.level_odo_km = self.odo_km

    def refuel(self, car: Car, liters: float | None = None, full: bool = False) -> str | None:
        """Заправка. Возвращает текст про уточнённый расход, если удалось посчитать."""
        note = None
        if full:
            self.pending_full = None
            if self.last_full_odo_km is not None:
                self.pending_full = {"dist": self.odo_km - self.last_full_odo_km,
                                     "liters_before": self.liters_since_full}
            if liters is not None:
                note = self.learn_from_full(car, liters)
            self.set_level(car.tank_l, car)
            self.last_full_odo_km = self.odo_km
            self.liters_since_full = 0.0
        else:
            if liters is None:
                raise ValueError("Укажите, сколько литров залили")
            cur = self.current_l(car)
            self.set_level((cur if cur is not None else 0.0) + liters, car)
            if self.last_full_odo_km is not None:
                self.liters_since_full += liters
        self.history.append({"odo": round(self.odo_km, 1), "liters": liters, "full": full})
        self.history = self.history[-20:]
        return note

    def learn_from_full(self, car: Car, liters: float) -> str | None:
        """Сколько вошло при заправке «до полного» → фактический расход с прошлой полной заправки."""
        p = self.pending_full
        self.pending_full = None
        if not p or p["dist"] < 80:
            return None
        used = p["liters_before"] + liters
        fact = used / p["dist"] * 100.0
        if not 2 <= fact <= 40:
            return None
        self.learned_l100 = fact if self.learned_l100 is None else 0.6 * self.learned_l100 + 0.4 * fact
        self.learned_samples += 1
        return (f"Фактический расход с прошлой полной заправки: {fact:.1f} л/100 км "
                f"({used:.0f} л на {p['dist']:.0f} км). Учитываю в прогнозе.")


_FRACTIONS = {"1/4": 0.25, "1/2": 0.5, "3/4": 0.75, "1/3": 1 / 3, "2/3": 2 / 3, "1/8": 0.125,
              "3/8": 0.375, "5/8": 0.625, "7/8": 0.875}


def parse_level(text: str, car: Car) -> float:
    """Разбирает остаток: «32», «32 л», «40%», «1/2», «полный», «пусто», «запас 280 км»."""
    t = text.strip().lower().replace(",", ".")
    if not t:
        raise ValueError("Пустое значение")
    if t in ("полный", "полн", "full", "фулл", "100%"):
        return car.tank_l
    if t in ("пусто", "пустой", "0", "лампочка"):
        return 0.0 if t == "0" else car.reserve_l
    m = re.fullmatch(r"(?:запас\s*)?(\d+(?:\.\d+)?)\s*км", t)
    if m:
        # Бортовой «запас хода» считается до пустого бака — переводим в литры по расходу.
        return float(m.group(1)) * car.consumption_l100 / 100.0
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*%", t)
    if m:
        return car.tank_l * float(m.group(1)) / 100.0
    if t in _FRACTIONS:
        return car.tank_l * _FRACTIONS[t]
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*(?:л|l|литр\w*)?", t)
    if m:
        return float(m.group(1))
    raise ValueError("Не понял остаток. Примеры: 32, 32 л, 40%, 1/2, полный, 280 км")
