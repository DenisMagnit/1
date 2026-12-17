"""Планировщик: какие АЗС с АИ-95+ впереди, до каких хватит топлива, о чём предупредить."""
from __future__ import annotations

from dataclasses import dataclass, field

from .aggregator import Station
from .fuel import Car, FuelState
from .geo import Route
from .models import Avail
from .tracker import ON_ROUTE_M, Position

ON_ROUTE_STATION_M = 400.0     # АЗС ближе к оси — «на трассе» (МФЗ)
MAX_STATION_OFFSET_M = 5000.0  # дальше от трассы АЗС не рассматриваем
HORIZON_MIN_KM = 150.0
HORIZON_MAX_KM = 700.0
LAST_CHANCE_KM = 30.0          # за сколько км предупреждать о «последней надёжной» АЗС
LOW_RANGE_STEPS = (150, 80, 40)
QUEUE_PENALTY_KM_PER_MIN = 1.5
MAX_LINES = 10


@dataclass
class StationView:
    st: Station
    ahead_km: float          # по трассе до точки напротив АЗС
    detour_km: float         # крюк туда-обратно, если АЗС в стороне
    on_route: bool
    opposite: bool           # вероятно, на встречной стороне трассы
    eta_min: int | None = None
    reach: str = "unknown"   # ok | reserve | no | unknown

    @property
    def dist_km(self) -> float:
        return max(0.0, self.ahead_km) + self.detour_km / 2


@dataclass
class Alert:
    key: str
    text: str
    level: str = "warn"      # info | warn | crit
    cooldown_s: int = 3600


@dataclass
class Plan:
    pos: Position
    direction: int
    direction_known: bool
    on_route: bool
    approach_km: float
    fuel_l: float | None
    range_km: float | None
    range_reserve_km: float | None
    consumption: float
    tank_l: float
    speed_kmh: float | None
    views: list[StationView] = field(default_factory=list)
    hidden_count: int = 0
    opposite_count: int = 0
    recommended: StationView | None = None
    last_confirmed: StationView | None = None
    next_confirmed_beyond: StationView | None = None
    alerts: list[Alert] = field(default_factory=list)
    stale: bool = False


def _reach(dist: float, rng: float | None, rng_res: float | None) -> str:
    if rng is None:
        return "unknown"
    if dist <= rng:
        return "ok"
    if rng_res is not None and dist <= rng_res:
        return "reserve"
    return "no"


def build_plan(route: Route, stations: list[Station], pos: Position, direction: int,
               car: Car, fuel: FuelState, speed_kmh: float | None = None) -> Plan:
    direction_known = direction != 0
    d = direction or 1
    on_route = pos.offset_m is not None and pos.offset_m <= ON_ROUTE_M
    approach_km = 0.0 if on_route or pos.offset_m is None else pos.offset_m / 1000.0 * 1.3

    fuel_l = fuel.current_l(car)
    cons = fuel.consumption(car)
    if fuel_l is not None and pos.extra_km:
        fuel_l = max(0.0, fuel_l - pos.extra_km * cons / 100.0)  # связи нет, но мы, скорее всего, едем
    rng = rng_res = None
    if fuel_l is not None:
        rng = max(0.0, fuel_l - car.reserve_l) / cons * 100.0
        rng_res = fuel_l / cons * 100.0

    plan = Plan(pos=pos, direction=d, direction_known=direction_known, on_route=on_route,
                approach_km=approach_km, fuel_l=fuel_l, range_km=rng, range_reserve_km=rng_res,
                consumption=cons, tank_l=car.tank_l, speed_kmh=speed_kmh)
    if pos.km is None:
        return plan

    horizon = min(HORIZON_MAX_KM, max(HORIZON_MIN_KM, (rng_res or 0.0) + 60.0))
    views: list[StationView] = []
    for st in stations:
        pr = st.proj
        if pr is None or pr.offset_m > MAX_STATION_OFFSET_M:
            continue
        ahead = (pr.km - pos.km) * d
        if ahead < -0.3 or ahead > horizon:
            continue
        st_on_route = pr.offset_m <= ON_ROUTE_STATION_M
        opposite = bool(direction_known and st_on_route and pr.offset_m >= 25
                        and pr.side_for(d) == -1)
        detour = 0.0
        if not st_on_route:
            one_way = pr.offset_m / 1000.0 * 1.3
            j = route.nearest_junction_km(pr.km)
            if j is not None:
                one_way += abs(pr.km - j)
            detour = 2 * one_way
        v = StationView(st=st, ahead_km=ahead, detour_km=detour, on_route=st_on_route,
                        opposite=opposite)
        dist = approach_km + v.dist_km
        v.reach = _reach(dist, rng, rng_res)
        if speed_kmh and speed_kmh >= 30:
            v.eta_min = int(round(dist / speed_kmh * 60))
        views.append(v)
    views.sort(key=lambda v: v.ahead_km)

    usable = [v for v in views if not v.opposite]
    plan.opposite_count = len(views) - len(usable)

    confirmed = [v for v in usable if v.st.verdict.confirmed]
    in_reach = [v for v in confirmed if v.reach in ("ok", "unknown")] or \
        [v for v in confirmed if v.reach == "reserve"]
    if rng is not None:
        # «Последняя надёжная» считается без резерва: на резерв не планируем.
        plan.last_confirmed = max((v for v in confirmed if v.reach == "ok"),
                                  key=lambda v: v.ahead_km, default=None)
        lc_km = plan.last_confirmed.ahead_km if plan.last_confirmed else -1.0
        plan.next_confirmed_beyond = next((v for v in confirmed if v.ahead_km > lc_km), None)

    # Рекомендация.
    if in_reach:
        low_fuel = fuel_l is None or fuel_l < car.tank_l * 0.5 or (rng is not None and rng < 200)
        last_near = plan.last_confirmed is not None and plan.last_confirmed.ahead_km <= LAST_CHANCE_KM
        if low_fuel or last_near:
            plan.recommended = min(
                in_reach,
                key=lambda v: v.dist_km + (v.st.verdict.queue_min or 0) * QUEUE_PENALTY_KM_PER_MIN)

    # Что показать: все подтверждённые/под вопросом, остальные — пока есть место.
    def prio(v: StationView) -> int:
        s = v.st.verdict.status
        if s in (Avail.YES, Avail.LOW):
            return 0
        if v.ahead_km <= 60:
            return 1
        return 2 if s == Avail.UNKNOWN else 3

    if len(usable) > MAX_LINES:
        keep = sorted(usable, key=lambda v: (prio(v), v.ahead_km))[:MAX_LINES]
        keep_ids = {id(v) for v in keep}
        plan.views = [v for v in usable if id(v) in keep_ids]
        plan.hidden_count = len(usable) - len(plan.views)
    else:
        plan.views = usable

    newest = [v.st.verdict.newest_age_min for v in usable[:15]
              if v.st.verdict.newest_age_min is not None]
    plan.stale = bool(usable) and (not newest or min(newest) > 180)

    plan.alerts = _alerts(plan, car, route)
    return plan


def _place(route: Route, km: float) -> str:
    p = route.place_near(km)
    return f" ({p})" if p else ""


def _alerts(plan: Plan, car: Car, route: Route) -> list[Alert]:
    alerts: list[Alert] = []
    est = " Позиция по оценке: связи не было {} мин.".format(int(plan.pos.age_s // 60)) \
        if plan.pos.estimated else ""
    rng = plan.range_km
    if rng is not None:
        for step in sorted(LOW_RANGE_STEPS):
            if rng < step:
                lvl = "crit" if step <= 40 else "warn"
                alerts.append(Alert(
                    key=f"low:{step}", level=lvl, cooldown_s=24 * 3600,
                    text=(f"Топливо: осталось ~{plan.fuel_l:.0f} л, без резерва хватит на "
                          f"~{rng:.0f} км (с резервом ~{plan.range_reserve_km:.0f} км).{est}")))
                break

    lc = plan.last_confirmed
    if lc is not None and lc.ahead_km <= LAST_CHANCE_KM:
        nxt = plan.next_confirmed_beyond
        tail = (f"Следующая подтверждённая — через {nxt.dist_km:.0f} км, а запаса хода ~{rng:.0f} км."
                if nxt else f"Дальше в пределах {rng:.0f} км подтверждённых АЗС с 95+ нет.")
        q = lc.st.verdict.queue_min
        qtxt = f" Очередь ~{q} мин." if q is not None else ""
        alerts.append(Alert(
            key=f"last:{lc.st.key}", level="warn", cooldown_s=3 * 3600,
            text=(f"Последний надёжный вариант: {lc.st.title}, км {route.sign_km(lc.st.proj.km)}"
                  f"{_place(route, lc.st.proj.km)}, через {lc.dist_km:.0f} км.{qtxt} {tail}{est}")))

    if rng is not None and plan.fuel_l is not None and plan.fuel_l < car.tank_l * 0.5:
        reachable_conf = [v for v in plan.views if v.st.verdict.confirmed and v.reach in ("ok", "reserve")]
        if not reachable_conf:
            probable = [v for v in plan.views if v.reach in ("ok", "reserve")
                        and (v.st.verdict.probable or v.st.verdict.status == Avail.LOW)][:3]
            if probable:
                lst = "; ".join(f"{v.st.title} через {v.dist_km:.0f} км" for v in probable)
                more = f" Вероятные варианты (свежих данных нет): {lst}."
            else:
                more = " Вероятных вариантов тоже не видно — подумайте о съезде с трассы."
            bucket = int(rng // 50) * 50
            alerts.append(Alert(
                key=f"noconf:{bucket}", level="crit" if rng < 80 else "warn", cooldown_s=45 * 60,
                text=(f"В пределах запаса хода (~{rng:.0f} км) нет АЗС с подтверждённым АИ-95+.{more}{est}")))
    return alerts
