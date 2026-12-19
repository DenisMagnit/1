"""Telegram-бот: живая геолокация → план заправок → обновляемая сводка и предупреждения."""
from __future__ import annotations

import asyncio
import logging
import re
import signal
import ssl
import time
from html import escape
from pathlib import Path

import certifi
import httpx
from aiogram import Bot, Dispatcher, F, Router
from aiogram.client.default import DefaultBotProperties
from aiogram.enums import ParseMode
from aiogram.exceptions import TelegramBadRequest, TelegramNetworkError
from aiogram.filters import Command, CommandObject, CommandStart
from aiogram.types import (CallbackQuery, InlineKeyboardButton, InlineKeyboardMarkup,
                           KeyboardButton, LinkPreviewOptions, Message, ReplyKeyboardMarkup)

from . import render
from .collector import Collector
from .config import Settings
from .fuel import Car, parse_level
from .geo import Route
from .models import Avail
from .planner import HORIZON_MAX_KM, Plan, build_plan
from .sources import build_sources
from .storage import Storage, UserState

log = logging.getLogger(__name__)

LIVE_FOREVER = 0x7FFFFFFF
BTN_STATUS = "📊 Сводка"
BTN_FULL = "⛽ Залил полный"
BTN_ADD = "➕ Долил литры"
BTN_LEVEL = "🛢 Сколько в баке"
BTN_POINT = "📍 Отправить точку"

HELP = """<b>Бот следит за АИ-95+ на маршруте Москва — М-12 — Уфа по вашей геопозиции.</b>

<b>1. Машина:</b> /car 50 8.5 — бак 50 л, расход 8,5 л/100 км на трассе (резерв по умолчанию 6 л; свой — третьим числом: /car 50 8.5 8).
<b>2. Остаток:</b> /fuel 35 · /fuel 60% · /fuel 1/2 · /fuel полный · /fuel 280 км (бортовой запас хода).
<b>3. Геопозиция:</b> 📎 → «Геопозиция» → «Транслировать геопозицию» → «Пока не выключу». Бот будет видеть, где вы, даже когда сам Telegram свёрнут. Когда связь пропадает, бот считает позицию по последней скорости, а сообщения придут, как только сеть вернётся.

<b>Заправки:</b> /refuel полный — залили до полного; /refuel полный 42 — до полного, вошло 42 л (бот уточнит реальный расход); /refuel 20 — долили 20 л.
<b>Прочее:</b> /status — свежая сводка · /dir — направление (вперёд/назад/авто) · /sources — состояние источников · /pause и /resume — выключить/включить уведомления.

Статусы: ✅ есть (отметка до 3 ч) · ☑️ «есть» было 3–6 ч назад · 🟡 мало, лимит или данные противоречат друг другу · ❌ нет · ❔ свежих данных нет, но 95+ в ассортименте.
Источники: ГдеБенз (отметки водителей: наличие, очереди, лимиты), сайт Лукойла (ассортимент, неработающие АЗС), OpenStreetMap (все АЗС у трассы). Отметки старше 6 часов не учитываются."""


def main_keyboard() -> ReplyKeyboardMarkup:
    return ReplyKeyboardMarkup(
        keyboard=[[KeyboardButton(text=BTN_STATUS), KeyboardButton(text=BTN_POINT, request_location=True)],
                  [KeyboardButton(text=BTN_FULL), KeyboardButton(text=BTN_ADD),
                   KeyboardButton(text=BTN_LEVEL)]],
        resize_keyboard=True, is_persistent=True)


def dashboard_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(inline_keyboard=[[
        InlineKeyboardButton(text="🔄 Обновить", callback_data="refresh"),
        InlineKeyboardButton(text="⇄ Направление", callback_data="dir:flip"),
    ]])


def ssl_context(extra_ca: Path | None) -> ssl.SSLContext:
    """Стандартные корневые сертификаты + (по желанию) дополнительный, например Минцифры."""
    ctx = ssl.create_default_context(cafile=certifi.where())
    if extra_ca:
        if not extra_ca.exists():
            raise SystemExit(f"EXTRA_CA_FILE не найден: {extra_ca}")
        ctx.load_verify_locations(cafile=str(extra_ca))
    return ctx


class App:
    def __init__(self, settings: Settings):
        self.s = settings
        self.route = Route.load(settings.route_path)
        self.storage = Storage(settings.db_path)
        self.http = httpx.AsyncClient(
            timeout=httpx.Timeout(20.0), follow_redirects=True, proxy=settings.http_proxy,
            verify=ssl_context(settings.extra_ca_file),
            headers={"User-Agent": settings.user_agent, "Accept-Language": "ru-RU,ru;q=0.9"})
        self.collector = Collector(self.route, self.storage,
                                   build_sources(self.http, settings), settings.stations_path)
        self.bot = Bot(settings.bot_token, default=DefaultBotProperties(
            parse_mode=ParseMode.HTML, link_preview=LinkPreviewOptions(is_disabled=True)))
        self.dp = Dispatcher()
        self.users: dict[int, UserState] = {}
        self.locks: dict[int, asyncio.Lock] = {}
        self.router = Router()
        self._register()
        self.dp.include_router(self.router)

    # --- служебное -----------------------------------------------------------
    def lock(self, chat_id: int) -> asyncio.Lock:
        return self.locks.setdefault(chat_id, asyncio.Lock())

    async def user(self, chat_id: int) -> UserState:
        if chat_id not in self.users:
            self.users[chat_id] = await self.storage.get_user(chat_id)
        return self.users[chat_id]

    def allowed(self, user_id: int | None) -> bool:
        return not self.s.allowed_users or (user_id is not None and user_id in self.s.allowed_users)

    def segment_for(self, u: UserState, now: float) -> tuple[float, float] | None:
        pos = u.tracker.position(self.route, now)
        if pos is None or pos.km is None:
            return None
        d = u.tracker.effective_direction
        rng = u.fuel.range_km(u.car, use_reserve=True)
        horizon = min(HORIZON_MAX_KM, max(250.0, (rng or 400.0) + 80.0))
        if d == 0:
            return pos.km - 120.0, pos.km + horizon
        return pos.km - 5.0 * d, pos.km + horizon * d

    def active(self, u: UserState, now: float) -> bool:
        last = u.tracker.last
        return last is not None and now - last.ts <= self.s.active_trip_s

    # --- оценка и отправка -------------------------------------------------
    async def evaluate(self, u: UserState, force_new: bool = False, quiet: bool = False) -> Plan | None:
        now = time.time()
        pos = u.tracker.position(self.route, now)
        if pos is None:
            if force_new:
                await self.bot.send_message(u.chat_id, "Пока не знаю, где вы. Включите трансляцию "
                                            "геопозиции (📎 → Геопозиция) или нажмите «📍 Отправить точку».")
            return None
        plan = build_plan(self.route, self.collector.stations, pos, u.tracker.effective_direction,
                          u.car, u.fuel, u.tracker.speed_kmh)
        u.last_eval_ts = now
        if not quiet and not u.paused:
            await self._send_alerts(u, plan, now)
        text = render.dashboard(plan, self.route, now, self.s.tz_hours, self.collector.data_ts)
        if not u.car_set:
            text += "\n\n<i>Параметры машины по умолчанию (бак 50 л, 8,5 л/100). Задайте свои: /car</i>"
        if force_new or u.dashboard_msg_id is None:
            msg = await self.bot.send_message(u.chat_id, text, reply_markup=dashboard_keyboard())
            u.dashboard_msg_id, u.dashboard_text = msg.message_id, text
        elif text != u.dashboard_text and not u.paused:
            try:
                await self.bot.edit_message_text(text, chat_id=u.chat_id, message_id=u.dashboard_msg_id,
                                                 reply_markup=dashboard_keyboard())
                u.dashboard_text = text
            except TelegramBadRequest as e:
                if "not modified" not in str(e):
                    msg = await self.bot.send_message(u.chat_id, text, reply_markup=dashboard_keyboard())
                    u.dashboard_msg_id, u.dashboard_text = msg.message_id, text
        await self.storage.save_user(u)
        return plan

    async def _send_alerts(self, u: UserState, plan: Plan, now: float) -> None:
        for a in plan.alerts:
            sent = u.alerts_sent.get(a.key)
            if sent is not None and now - sent < a.cooldown_s:
                continue
            await self.bot.send_message(u.chat_id, render.alert_text(a.text, a.level))
            u.alerts_sent[a.key] = now
        # Рекомендованная АЗС «сломалась» — 95 там больше нет.
        if u.rec_key:
            st = self.collector.station_by_key(u.rec_key)
            if st and st.verdict.status == Avail.NO and u.rec_status != Avail.NO.value:
                nxt = plan.recommended
                tail = ""
                if nxt and nxt.st.key != u.rec_key:
                    tail = (f" Новая рекомендация: {nxt.st.title}, {self.route.km_label(nxt.st.proj.km)}, "
                            f"через {nxt.dist_km:.0f} км.")
                await self.bot.send_message(u.chat_id, render.alert_text(
                    f"На {st.title} ({self.route.km_label(st.proj.km)}) АИ-95+ больше нет по свежим "
                    f"отметкам.{tail}", "warn"))
            if st:
                u.rec_status = st.verdict.status.value
        if plan.recommended:
            if plan.recommended.st.key != u.rec_key:
                u.rec_key = plan.recommended.st.key
                u.rec_status = plan.recommended.st.verdict.status.value
        # Чистим старые ключи.
        u.alerts_sent = {k: v for k, v in u.alerts_sent.items() if now - v < 2 * 24 * 3600}

    async def refresh_for(self, u: UserState, force: bool = False, timeout: float = 15.0) -> None:
        """Обновляет данные впереди. Если источники медленные — не ждём дольше timeout,
        а пересчитаем сводку, когда обновление закончится."""
        seg = self.segment_for(u, time.time())
        if seg is None:
            return
        task = asyncio.create_task(self.collector.refresh([seg], force=force))
        done, _ = await asyncio.wait({task}, timeout=timeout)
        if not done:
            task.add_done_callback(lambda t, cid=u.chat_id: asyncio.create_task(self._after_refresh(cid, t)))

    async def _after_refresh(self, chat_id: int, task: asyncio.Task) -> None:
        if task.cancelled() or task.exception() is not None or not task.result():
            return
        async with self.lock(chat_id):
            await self.evaluate(self.users[chat_id])

    # --- фоновые циклы ---------------------------------------------------------
    async def collector_loop(self) -> None:
        while True:
            try:
                now = time.time()
                segs = []
                for cid in list(self.users):
                    u = self.users[cid]
                    if self.active(u, now) and (seg := self.segment_for(u, now)):
                        segs.append(seg)
                if segs and await self.collector.refresh(segs):
                    for cid in list(self.users):
                        u = self.users[cid]
                        if self.active(u, now):
                            async with self.lock(cid):
                                await self.evaluate(u)
                await self.storage.purge_reports()
            except Exception:  # noqa: BLE001
                log.exception("collector loop")
            await asyncio.sleep(60)

    async def eval_loop(self) -> None:
        while True:
            await asyncio.sleep(self.s.eval_interval_s)
            now = time.time()
            for cid in list(self.users):
                u = self.users[cid]
                try:
                    if not self.active(u, now):
                        continue
                    async with self.lock(cid):
                        if now - u.last_eval_ts >= self.s.eval_interval_s - 5:
                            await self.evaluate(u)
                        await self._check_live_expired(u, now)
                except Exception:  # noqa: BLE001
                    log.exception("eval loop for %s", cid)

    async def _check_live_expired(self, u: UserState, now: float) -> None:
        if u.live_until and now > u.live_until and not u.live_warned and not u.paused:
            await self.bot.send_message(
                u.chat_id, "📍 Трансляция геопозиции закончилась. Если вы ещё в пути — включите её снова: "
                "📎 → Геопозиция → «Транслировать» → «Пока не выключу».")
            u.live_warned = True
            await self.storage.save_user(u)

    # --- обработчики -----------------------------------------------------------
    def _register(self) -> None:
        r = self.router

        @r.message(CommandStart())
        @r.message(Command("help"))
        async def start(m: Message) -> None:
            if not self.allowed(m.from_user and m.from_user.id):
                await m.answer("Это личный бот. Ваш Telegram ID: "
                               f"<code>{m.from_user.id if m.from_user else '?'}</code>")
                return
            await self.user(m.chat.id)
            text = HELP
            if not self.s.allowed_users and m.from_user:
                text += ("\n\n⚠️ Сейчас бот отвечает всем. Ваш Telegram ID: "
                         f"<code>{m.from_user.id}</code> — добавьте настройку ALLOWED_USERS с этим числом "
                         "(на Amvera — вкладка «Переменные», на своём сервере — файл .env) "
                         "и перезапустите бота.")
            await m.answer(text, reply_markup=main_keyboard())

        @r.message(Command("car"))
        async def car(m: Message, command: CommandObject) -> None:
            if not self.allowed(m.from_user and m.from_user.id):
                return
            async with self.lock(m.chat.id):
                u = await self.user(m.chat.id)
                args = (command.args or "").replace(",", ".").split()
                if not args:
                    await m.answer(f"Сейчас: бак {u.car.tank_l:g} л, расход {u.car.consumption_l100:g} л/100 км, "
                                   f"резерв {u.car.reserve_l:g} л. Изменить: /car 50 8.5 [резерв]")
                    return
                try:
                    vals = [float(re.sub(r"[^\d.]", "", a)) for a in args[:3]]
                    new = Car(tank_l=vals[0], consumption_l100=vals[1] if len(vals) > 1 else u.car.consumption_l100,
                              reserve_l=vals[2] if len(vals) > 2 else min(u.car.reserve_l, vals[0] * 0.15))
                    new.validate()
                except (ValueError, IndexError) as e:
                    await m.answer(f"Не получилось: {escape(str(e))}. Пример: /car 50 8.5 6")
                    return
                u.car, u.car_set = new, True
                await self.storage.save_user(u)
                await m.answer(f"Записал: бак {new.tank_l:g} л, расход {new.consumption_l100:g} л/100 км, "
                               f"резерв {new.reserve_l:g} л.")
                if u.tracker.last:
                    await self.evaluate(u, quiet=True)

        @r.message(Command("fuel"))
        async def fuel(m: Message, command: CommandObject) -> None:
            if not self.allowed(m.from_user and m.from_user.id):
                return
            if not command.args:
                async with self.lock(m.chat.id):
                    u = await self.user(m.chat.id)
                    u.awaiting = "level"
                    await self.storage.save_user(u)
                await m.answer("Сколько сейчас в баке? Литры (35), проценты (60%), доля (1/2), «полный» "
                               "или бортовой запас хода (280 км).")
                return
            await self._set_level(m, command.args)

        @r.message(Command("refuel"))
        async def refuel(m: Message, command: CommandObject) -> None:
            if not self.allowed(m.from_user and m.from_user.id):
                return
            await self._refuel(m, command.args or "")

        @r.message(Command("status"))
        @r.message(F.text == BTN_STATUS)
        async def status(m: Message) -> None:
            if not self.allowed(m.from_user and m.from_user.id):
                return
            async with self.lock(m.chat.id):
                u = await self.user(m.chat.id)
                await self.refresh_for(u)
                await self.evaluate(u, force_new=True, quiet=True)

        @r.message(Command("dir"))
        async def direction(m: Message, command: CommandObject) -> None:
            if not self.allowed(m.from_user and m.from_user.id):
                return
            arg = (command.args or "").strip().lower()
            async with self.lock(m.chat.id):
                u = await self.user(m.chat.id)
                if arg in ("+", "вперёд", "вперед", "восток", "east", "казань", "екатеринбург", "1"):
                    u.tracker.manual_direction = 1
                elif arg in ("-", "назад", "москва", "west", "запад", "-1"):
                    u.tracker.manual_direction = -1
                elif arg in ("авто", "auto", "0"):
                    u.tracker.manual_direction = 0
                else:
                    await m.answer(f"/dir вперёд — {escape(self.route.forward_label)}\n"
                                   f"/dir назад — {escape(self.route.backward_label)}\n"
                                   "/dir авто — определять по движению")
                    return
                await self.storage.save_user(u)
                await m.answer("Направление: " + {1: self.route.forward_label, -1: self.route.backward_label,
                                                  0: "автоматически"}[u.tracker.manual_direction])
                if u.tracker.last:
                    await self.refresh_for(u)
                    await self.evaluate(u, quiet=True)

        @r.message(Command("sources"))
        async def sources(m: Message) -> None:
            if not self.allowed(m.from_user and m.from_user.id):
                return
            lines = ["<b>Источники</b>"]
            for h in self.collector.health():
                if h["error"]:
                    st = f"❌ {escape(h['error'][:150])}"
                elif h["last_ok"]:
                    st = f"✅ {render.local_time(h['last_ok'], self.s.tz_hours)}, АЗС в ответе: {h['count']}"
                else:
                    st = "ещё не запрашивался (опрашиваю, когда вы в пути)"
                lines.append(f"• {escape(h['title'])}: {st}")
            lines.append(f"Всего АЗС у трассы в базе: {len(self.collector.stations)}")
            await m.answer("\n".join(lines))

        @r.message(Command("pause"))
        async def pause(m: Message) -> None:
            if not self.allowed(m.from_user and m.from_user.id):
                return
            async with self.lock(m.chat.id):
                u = await self.user(m.chat.id)
                u.paused = True
                await self.storage.save_user(u)
            await m.answer("Уведомления выключены. Сводка по запросу — /status. Включить — /resume.")

        @r.message(Command("resume"))
        async def resume(m: Message) -> None:
            if not self.allowed(m.from_user and m.from_user.id):
                return
            async with self.lock(m.chat.id):
                u = await self.user(m.chat.id)
                u.paused = False
                await self.storage.save_user(u)
            await m.answer("Уведомления включены.")

        @r.message(F.text == BTN_FULL)
        async def btn_full(m: Message) -> None:
            if not self.allowed(m.from_user and m.from_user.id):
                return
            async with self.lock(m.chat.id):
                u = await self.user(m.chat.id)
                u.awaiting = "full_liters"
                await self.storage.save_user(u)
            await self._refuel(m, "полный")
            await m.answer("Если знаете, сколько литров вошло, пришлите число — уточню реальный расход.")

        @r.message(F.text == BTN_ADD)
        async def btn_add(m: Message) -> None:
            if not self.allowed(m.from_user and m.from_user.id):
                return
            async with self.lock(m.chat.id):
                u = await self.user(m.chat.id)
                u.awaiting = "add"
                await self.storage.save_user(u)
            await m.answer("Сколько литров долили?")

        @r.message(F.text == BTN_LEVEL)
        async def btn_level(m: Message) -> None:
            if not self.allowed(m.from_user and m.from_user.id):
                return
            async with self.lock(m.chat.id):
                u = await self.user(m.chat.id)
                u.awaiting = "level"
                await self.storage.save_user(u)
            await m.answer("Сколько сейчас в баке? Литры (35), проценты (60%), доля (1/2), «полный» "
                           "или бортовой запас хода (280 км).")

        @r.message(F.location)
        async def location(m: Message) -> None:
            await self._on_location(m, edited=False)

        @r.edited_message(F.location)
        async def location_edit(m: Message) -> None:
            await self._on_location(m, edited=True)

        @r.callback_query(F.data == "refresh")
        async def cb_refresh(c: CallbackQuery) -> None:
            if not self.allowed(c.from_user.id):
                return
            await c.answer("Обновляю…")
            async with self.lock(c.message.chat.id):
                u = await self.user(c.message.chat.id)
                u.dashboard_msg_id = c.message.message_id
                await self.refresh_for(u, force=True)
                await self.evaluate(u, quiet=True)

        @r.callback_query(F.data == "dir:flip")
        async def cb_dir(c: CallbackQuery) -> None:
            if not self.allowed(c.from_user.id):
                return
            async with self.lock(c.message.chat.id):
                u = await self.user(c.message.chat.id)
                cur = u.tracker.effective_direction or 1
                u.tracker.manual_direction = -cur
                await c.answer("Направление: " + (self.route.forward_label if -cur > 0
                                                 else self.route.backward_label) + ". Вернуть авто: /dir авто")
                await self.refresh_for(u)
                await self.evaluate(u, quiet=True)

        @r.message(F.text)
        async def text(m: Message) -> None:
            if not self.allowed(m.from_user and m.from_user.id):
                return
            u = await self.user(m.chat.id)
            if u.awaiting == "level":
                await self._set_level(m, m.text)
            elif u.awaiting == "add":
                await self._refuel(m, m.text)
            elif u.awaiting == "full_liters":
                async with self.lock(m.chat.id):
                    u.awaiting = None
                    try:
                        liters = float(m.text.replace(",", ".").split()[0])
                    except ValueError:
                        await m.answer("Нужно число литров. Команды — /help")
                        return
                    note = u.fuel.learn_from_full(u.car, liters)
                    await self.storage.save_user(u)
                await m.answer(note or "Записал. Для расчёта реального расхода нужны две полные заправки "
                               "подряд и хотя бы 80 км между ними.")
            else:
                await m.answer("Не понял. Команды — /help", reply_markup=main_keyboard())

    async def _set_level(self, m: Message, raw: str) -> None:
        async with self.lock(m.chat.id):
            u = await self.user(m.chat.id)
            try:
                liters = parse_level(raw, u.car)
            except ValueError as e:
                await m.answer(escape(str(e)))
                return
            u.awaiting = None
            u.fuel.set_level(liters, u.car)
            u.reset_fuel_alerts()
            await self.storage.save_user(u)
            rng = u.fuel.range_km(u.car)
            await m.answer(f"В баке ~{u.fuel.current_l(u.car):.0f} л, без резерва хватит на ~{rng:.0f} км.",
                           reply_markup=main_keyboard())
            if u.tracker.last:
                await self.evaluate(u, quiet=True)

    async def _refuel(self, m: Message, raw: str) -> None:
        async with self.lock(m.chat.id):
            u = await self.user(m.chat.id)
            t = raw.strip().lower().replace(",", ".")
            full = any(w in t for w in ("полн", "full", "фулл"))
            num = re.search(r"\d+(?:\.\d+)?", t)
            liters = float(num.group()) if num else None
            if not full and liters is None:
                await m.answer("Примеры: /refuel полный · /refuel полный 42 · /refuel 20")
                return
            if u.awaiting != "full_liters":
                u.awaiting = None
            try:
                note = u.fuel.refuel(u.car, liters=liters, full=full)
            except ValueError as e:
                await m.answer(escape(str(e)))
                return
            u.reset_fuel_alerts()
            await self.storage.save_user(u)
            rng = u.fuel.range_km(u.car)
            msg = f"⛽ Записал. В баке ~{u.fuel.current_l(u.car):.0f} л, без резерва хватит на ~{rng:.0f} км."
            if note:
                msg += "\n" + escape(note)
            await m.answer(msg, reply_markup=main_keyboard())
            if u.tracker.last:
                await self.evaluate(u, quiet=True)

    async def _on_location(self, m: Message, edited: bool) -> None:
        if not self.allowed(m.from_user and m.from_user.id):
            return
        loc = m.location
        ed = m.edit_date if edited else None
        if ed is None:
            ts = m.date.timestamp()
        else:
            ts = ed.timestamp() if hasattr(ed, "timestamp") else float(ed)
        async with self.lock(m.chat.id):
            u = await self.user(m.chat.id)
            new_trip = u.tracker.last is None or time.time() - u.tracker.last.ts > self.s.active_trip_s
            if loc.live_period:
                u.live_until = None if loc.live_period >= LIVE_FOREVER else m.date.timestamp() + loc.live_period
                u.live_msg_id = m.message_id
                u.live_warned = False
            elif edited and u.live_msg_id == m.message_id:
                u.live_until = time.time()  # трансляцию остановили
            dist = u.tracker.update(self.route, ts, loc.latitude, loc.longitude, loc.horizontal_accuracy)
            u.fuel.add_distance(dist)
            if new_trip or not edited:
                await self.refresh_for(u)
                await self.evaluate(u, force_new=True)
            elif time.time() - u.last_eval_ts >= self.s.location_min_interval_s:
                await self.evaluate(u)
            else:
                await self.storage.save_user(u)

    async def _stop_polling(self) -> None:
        try:
            await self.dp.stop_polling()
        except RuntimeError:
            pass  # polling ещё не запущен (ждём сеть)

    # --- запуск --------------------------------------------------------------
    async def run(self) -> None:
        await self.storage.open()
        await self.collector.load_cache()
        for u in await self.storage.all_users():
            self.users[u.chat_id] = u
        tasks = [asyncio.create_task(self.collector_loop()), asyncio.create_task(self.eval_loop())]
        try:
            try:
                await self.bot.delete_webhook(drop_pending_updates=False)
            except Exception as e:  # noqa: BLE001 — сеть может быть недоступна; polling сам переподключится
                log.warning("delete_webhook failed: %s", e)
            stop = asyncio.Event()

            def on_signal() -> None:
                stop.set()
                asyncio.ensure_future(self._stop_polling())

            loop = asyncio.get_running_loop()
            for sig in (signal.SIGTERM, signal.SIGINT):
                try:
                    loop.add_signal_handler(sig, on_signal)
                except (NotImplementedError, RuntimeError):
                    pass
            while not stop.is_set():
                try:
                    await self.dp.start_polling(self.bot, handle_signals=False,
                                                allowed_updates=["message", "edited_message",
                                                                 "callback_query"])
                    break
                except TelegramNetworkError as e:
                    log.warning("Telegram недоступен (%s) — повтор через 30 с", e)
                    try:
                        await asyncio.wait_for(stop.wait(), 30)
                    except asyncio.TimeoutError:
                        pass
        finally:
            for t in tasks:
                t.cancel()
            await self.http.aclose()
            await self.storage.close()
            await self.bot.session.close()
