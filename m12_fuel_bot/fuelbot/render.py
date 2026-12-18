"""Тексты сообщений бота (HTML-разметка Telegram)."""
from __future__ import annotations

from datetime import datetime, timezone, timedelta
from html import escape

from .aggregator import SOURCE_TITLES
from .geo import Route
from .models import Avail
from .planner import Plan, StationView

ICON = {Avail.YES: "✅", Avail.LOW: "🟡", Avail.NO: "❌"}
WORD = {Avail.YES: "есть", Avail.LOW: "мало/лимит", Avail.NO: "нет", Avail.UNKNOWN: "?"}


def fmt_age(minutes: int | None) -> str:
    if minutes is None:
        return "—"
    if minutes < 1:
        return "только что"
    if minutes < 60:
        return f"{minutes} мин назад"
    h, m = divmod(minutes, 60)
    return f"{h} ч {m} мин назад" if m and h < 3 else f"{h} ч назад"


def fmt_dur(minutes: int) -> str:
    if minutes < 60:
        return f"{minutes} мин"
    h, m = divmod(minutes, 60)
    return f"{h} ч {m:02d} мин"


def local_time(ts: float, tz_hours: int) -> str:
    return datetime.fromtimestamp(ts, tz=timezone(timedelta(hours=tz_hours))).strftime("%H:%M")


def _station_icon(v: StationView) -> str:
    vd = v.st.verdict
    if vd.status == Avail.YES and not vd.conflict and not vd.confirmed:
        return "☑️"   # «есть», но отметке больше 3 ч
    if vd.status in ICON and not (vd.status == Avail.YES and vd.conflict):
        return ICON[vd.status]
    if vd.conflict:
        return "🟡"
    return "❔" if vd.probable else "▫️"


def _grades(v: StationView) -> str:
    vd = v.st.verdict
    if not vd.grades:
        return "ассортимент неизвестен"
    if all(s == Avail.UNKNOWN for s in vd.grades.values()):
        txt = "в ассортименте: " + ", ".join(
            f"{o}" + (f" {vd.prices[o]:.2f}₽" if vd.prices.get(o) else "") for o in sorted(vd.grades))
        return txt + (" (предположительно)" if vd.assumed_assortment else "")
    parts = []
    for o in sorted(vd.grades):
        s = vd.grades[o]
        price = vd.prices.get(o)
        p = f" {price:.2f}₽" if price else ""
        mark = "" if s == Avail.UNKNOWN else f" {WORD[s]}"
        parts.append(f"{o}{mark}{p}")
    txt = ", ".join(parts)
    if vd.assumed_assortment:
        txt += " (предположительно)"
    return txt


def _evidence(v: StationView) -> str:
    vd = v.st.verdict
    if not vd.evidence:
        return "свежих отметок нет"
    seen: dict[str, int] = {}
    for e in vd.evidence:
        seen.setdefault(e.source, e.age_min)
    return ", ".join(f"{SOURCE_TITLES.get(s, s)} {fmt_age(a)}" for s, a in seen.items())


def nav_link(v: StationView) -> str:
    """Маршрут в Яндекс Картах/Навигаторе и карточка АЗС в 2ГИС (там наличие по оплатам Сбера)."""
    lat, lon = v.st.lat, v.st.lon
    route = f'<a href="https://yandex.ru/maps/?rtext=~{lat:.6f},{lon:.6f}&amp;rtt=auto">маршрут</a>'
    gis = f'<a href="https://2gis.ru/?m={lon:.6f}%2C{lat:.6f}%2F17">2ГИС</a>'
    return f"{route} · {gis}"


def station_line(v: StationView, route: Route) -> str:
    st, vd = v.st, v.st.verdict
    km = route.km_label(st.proj.km)
    head = f"{_station_icon(v)} <b>+{max(0.0, v.ahead_km):.0f} км</b> · {km} · {escape(st.title)}"
    bits = [_grades(v)]
    if vd.queue_min is not None:
        bits.append(f"очередь ~{vd.queue_min} мин")
    elif vd.queue_text:
        bits.append(f"очередь: {escape(vd.queue_text)}")
    if vd.limit_l:
        bits.append(f"лимит {vd.limit_l} л")
    if vd.is_open is False:
        bits.append("не работает")
    if vd.note:
        bits.append(escape(vd.note))
    if not v.on_route:
        bits.append(f"в стороне, крюк ~{v.detour_km:.0f} км")
    if v.reach == "no":
        bits.append("⛔ не хватит топлива")
    elif v.reach == "reserve":
        bits.append("⚠️ только на резерве")
    if v.eta_min is not None:
        bits.append(f"≈{fmt_dur(v.eta_min)}")
    line2 = " · ".join(bits)
    return f"{head}\n    {line2}\n    <i>{escape(_evidence(v))}</i>"


def dashboard(plan: Plan, route: Route, now_ts: float, tz_hours: int = 3,
              data_ts: float | None = None) -> str:
    pos = plan.pos
    lines = []
    dir_label = route.forward_label if plan.direction > 0 else route.backward_label
    if pos.km is None:
        lines.append("⛽ <b>Вы далеко от М-12</b> — показываю, когда окажетесь ближе 50 км к трассе.")
        lines.extend(_fuel_lines(plan))
        return "\n".join(lines)

    place = route.place_near(pos.km)
    where = f"{route.km_label(pos.km)}" + (f" ({escape(place)})" if place else "")
    lines.append(f"⛽ <b>{escape(route.name)} {escape(dir_label)}</b> · {where}")
    if not plan.direction_known:
        lines.append("↔️ Направление пока не определено — считаю, что вы едете "
                     f"{escape(dir_label)}. Поменять: /dir")
    if pos.estimated:
        lines.append(f"📡 Связи нет {int(pos.age_s // 60)} мин — позиция и остаток <b>по оценке</b>")
    elif pos.age_s > 15 * 60:
        lines.append(f"📍 Последняя точка {fmt_age(int(pos.age_s // 60))}")
    if not plan.on_route and plan.approach_km:
        lines.append(f"🛣 До трассы ~{plan.approach_km:.0f} км")
    meta = [local_time(now_ts, tz_hours)]
    if plan.speed_kmh and plan.speed_kmh >= 5:
        meta.append(f"{plan.speed_kmh:.0f} км/ч")
    lines.append("🕒 " + " · ".join(meta))
    lines.extend(_fuel_lines(plan, route))
    if plan.remaining_km is not None and plan.end_name:
        tail = ""
        if plan.enough_to_end and plan.fuel_at_end_l is not None:
            tail = f" — топлива хватит, на финише ~{plan.fuel_at_end_l:.0f} л ✅"
        lines.append(f"🏁 До {escape(_genitive(plan.end_name))} ~{plan.remaining_km:.0f} км{tail}")
    lines.append("")

    if not plan.views:
        lines.append("Впереди в пределах горизонта АЗС не найдено.")
    else:
        lines.append("<b>Впереди, АИ-95 и выше:</b>")
        for v in plan.views:
            lines.append(station_line(v, route))
        if plan.hidden_count:
            lines.append(f"<i>…и ещё {plan.hidden_count} АЗС — без свежих данных или за пределами запаса хода</i>")
    if plan.opposite_count:
        lines.append(f"<i>На встречной стороне ещё {plan.opposite_count} АЗС — не показываю.</i>")
    lines.append("")

    if plan.recommended:
        r = plan.recommended
        q = f", очередь ~{r.st.verdict.queue_min} мин" if r.st.verdict.queue_min is not None else ""
        head = "Вероятнее всего (подтверждений моложе 3 ч нет)" if plan.recommended_stale else "Заправиться"
        lines.append(f"👉 <b>{head}:</b> {escape(r.st.title)}, {route.km_label(r.st.proj.km)}, "
                     f"через {r.dist_km:.0f} км{q} · {nav_link(r)}")
    if plan.last_confirmed and plan.last_confirmed is not plan.recommended:
        lc = plan.last_confirmed
        lines.append(f"🧭 Последняя подтверждённая в пределах запаса: {route.km_label(lc.st.proj.km)}"
                     f" ({escape(lc.st.title)}), через {lc.dist_km:.0f} км · {nav_link(lc)}")
    if plan.stale:
        lines.append("⚠️ По АЗС впереди нет свежих (до 3 ч) отметок — статусы «по ассортименту».")
    if data_ts:
        lines.append(f"<i>Данные АЗС обновлены в {local_time(data_ts, tz_hours)}</i>")
    return "\n".join(lines).strip()


_GENITIVE = {"Уфа": "Уфы", "Москва": "Москвы", "Казань": "Казани", "Екатеринбург": "Екатеринбурга"}


def _genitive(name: str) -> str:
    return _GENITIVE.get(name, name)


def _fuel_lines(plan: Plan, route: Route | None = None) -> list[str]:
    if plan.fuel_l is None:
        return ["🛢 Остаток топлива не задан — /fuel 35 (литры), /fuel 60% или /fuel 1/2"]
    pct = plan.fuel_l / plan.tank_l * 100
    s = (f"🛢 ~{plan.fuel_l:.0f} л ({pct:.0f}%) · хватит на ~<b>{plan.range_km:.0f} км</b>"
         f" (+{plan.range_reserve_km - plan.range_km:.0f} км резерв) · {plan.consumption:.1f} л/100")
    out = [s]
    if route is not None and plan.pos.km is not None and plan.range_km is not None:
        end_km = plan.pos.km + plan.direction * (plan.range_km - plan.approach_km)
        end_km = max(0.0, min(route.length_km, end_km))
        place = route.place_near(end_km)
        tail = f"до {route.km_label(end_km)}" + (f" ({escape(place)})" if place else "")
        if plan.speed_kmh and plan.speed_kmh >= 30:
            tail += f", ≈{fmt_dur(int(plan.range_km / plan.speed_kmh * 60))} при текущей скорости"
        out.append(f"    {tail}")
    return out


def alert_text(text: str, level: str) -> str:
    icon = {"crit": "🚨", "warn": "⚠️", "info": "ℹ️"}.get(level, "ℹ️")
    return f"{icon} {escape(text)}"
