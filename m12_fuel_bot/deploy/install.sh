#!/usr/bin/env bash
# Установка бота «АИ-95+ на М-12» на сервер с Ubuntu 22.04 / 24.04.
# Запуск из распакованной папки бота:  sudo bash deploy/install.sh
set -euo pipefail

DIR="$(cd "$(dirname "$0")/.." && pwd)"
cd "$DIR"

if [ "$(id -u)" -ne 0 ]; then
  echo "Запустите от root:  sudo bash deploy/install.sh"
  exit 1
fi

echo "== 1/4 Docker"
if ! docker compose version >/dev/null 2>&1; then
  apt-get update -y
  apt-get install -y docker.io docker-compose-v2 curl || true
  if ! docker compose version >/dev/null 2>&1; then
    echo "Пакетов из репозитория Ubuntu не хватило — ставлю Docker официальным скриптом"
    curl -fsSL https://get.docker.com | sh
  fi
  systemctl enable --now docker
fi
docker compose version

echo "== 2/4 Настройки (.env)"
if [ ! -f .env ]; then
  cp .env.example .env
fi
if grep -qx 'BOT_TOKEN=123456789:AA\.\.\.' .env || ! grep -q '^BOT_TOKEN=..*' .env; then
  read -rsp "Токен бота от @BotFather (ввод не отображается): " TOKEN
  echo
  if ! printf '%s' "$TOKEN" | grep -Eq '^[0-9]+:[A-Za-z0-9_-]{30,}$'; then
    echo "Похоже, это не токен бота (ожидается вид 123456789:AA...). Запустите скрипт ещё раз."
    exit 1
  fi
  sed -i "s|^BOT_TOKEN=.*|BOT_TOKEN=${TOKEN}|" .env
  chmod 600 .env
fi

echo "== 3/4 Проверка сети"
for u in https://api.telegram.org https://gdebenz.ru https://auto.lukoil.ru; do
  if curl -s -o /dev/null -m 15 "$u"; then echo "  ok   $u"; else echo "  НЕТ  $u  — бот без него работать не сможет"; fi
done

echo "== 4/4 Сборка и запуск"
docker compose up -d --build
sleep 5
docker compose ps
echo
echo "Готово. Дальше:"
echo "  1. Напишите своему боту /start — он покажет ваш Telegram ID."
echo "  2. Впишите ID в ALLOWED_USERS в файле $DIR/.env и выполните:  cd $DIR && docker compose up -d"
echo "  Логи:  cd $DIR && docker compose logs -f --tail=50"
