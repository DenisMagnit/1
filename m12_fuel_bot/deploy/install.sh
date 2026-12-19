#!/usr/bin/env bash
# Установка бота «АИ-95+ на М-12» на сервер с Ubuntu 22.04 / 24.04.
# Запуск из распакованной папки бота:  sudo bash deploy/install.sh
# Бот ставится в Docker, а если Docker на сервере не работает — как системная служба (systemd).
set -euo pipefail

DIR="$(cd "$(dirname "$0")/.." && pwd)"
cd "$DIR"
VENV=/opt/m12bot-venv
SERVICE=m12bot

if [ "$(id -u)" -ne 0 ]; then
  echo "Запустите от root:  sudo bash deploy/install.sh"
  exit 1
fi

echo "== 1/5 Память"
MEM_MB=$(awk '/MemTotal/ {print int($2/1024)}' /proc/meminfo)
SWAP_MB=$(awk '/SwapTotal/ {print int($2/1024)}' /proc/meminfo)
echo "  памяти ${MEM_MB} МБ, подкачки ${SWAP_MB} МБ"
if [ "$MEM_MB" -lt 1500 ] && [ "$SWAP_MB" -lt 512 ] && [ ! -f /swapfile ]; then
  echo "  памяти мало — пробую добавить файл подкачки 1 ГБ"
  if { fallocate -l 1G /swapfile 2>/dev/null || dd if=/dev/zero of=/swapfile bs=1M count=1024 status=none; } \
     && chmod 600 /swapfile && mkswap /swapfile >/dev/null 2>&1 && swapon /swapfile 2>/dev/null; then
    grep -q '^/swapfile' /etc/fstab || echo '/swapfile none swap sw 0 0' >> /etc/fstab
    echo "  подкачка включена"
  else
    swapoff /swapfile 2>/dev/null || true
    rm -f /swapfile
    echo "  на этом сервере подкачку включить нельзя — продолжаю без неё"
  fi
fi

echo "== 2/5 Настройки (.env)"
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
fi
chmod 600 .env

echo "== 3/5 Проверка сети"
command -v curl >/dev/null || { apt-get update -y >/dev/null && apt-get install -y curl >/dev/null; }
NET_OK=1
for u in https://api.telegram.org https://gdebenz.ru https://auto.lukoil.ru; do
  if curl -s -o /dev/null -m 15 "$u"; then
    echo "  ok   $u"
  else
    echo "  НЕТ  $u"
    NET_OK=0
  fi
done
if [ "$NET_OK" -ne 1 ]; then
  echo "  Внимание: часть адресов недоступна. Без api.telegram.org бот работать не сможет."
fi

install_docker() {
  if docker compose version >/dev/null 2>&1 && docker info >/dev/null 2>&1; then
    return 0
  fi
  apt-get update -y
  apt-get install -y docker.io docker-compose-v2 || true
  if ! docker compose version >/dev/null 2>&1; then
    curl -fsSL https://get.docker.com | sh || return 1
  fi
  systemctl enable --now docker || return 1
  docker info >/dev/null 2>&1
}

run_with_docker() {
  docker compose up -d --build && sleep 5 && docker compose ps
}

run_with_systemd() {
  apt-get update -y
  apt-get install -y python3 python3-venv python3-pip
  python3 -m venv "$VENV"
  "$VENV/bin/pip" install --upgrade pip >/dev/null
  "$VENV/bin/pip" install -r requirements.txt
  cat > /etc/systemd/system/$SERVICE.service <<UNIT
[Unit]
Description=M12 fuel bot (AI-95+ on M-12)
After=network-online.target
Wants=network-online.target

[Service]
WorkingDirectory=$DIR
ExecStart=$VENV/bin/python -m fuelbot
Restart=always
RestartSec=15

[Install]
WantedBy=multi-user.target
UNIT
  systemctl daemon-reload
  systemctl enable --now $SERVICE
  sleep 5
  systemctl --no-pager status $SERVICE | head -5
}

echo "== 4/5 Установка"
MODE=docker
if ! { install_docker && run_with_docker; }; then
  echo "  Docker на этом сервере не заработал — ставлю бота как системную службу"
  MODE=systemd
  run_with_systemd
fi
echo "$MODE" > .deploy_mode

echo "== 5/5 Готово (режим: $MODE)"
echo "  1. Напишите своему боту /start — он покажет ваш Telegram ID."
echo "  2. Впишите ID в строку ALLOWED_USERS= в файле $DIR/.env  (команда: nano $DIR/.env)"
if [ "$MODE" = docker ]; then
  echo "  3. Перезапуск:  cd $DIR && docker compose up -d"
  echo "  Логи:          cd $DIR && docker compose logs -f --tail=50"
else
  echo "  3. Перезапуск:  systemctl restart $SERVICE"
  echo "  Логи:          journalctl -u $SERVICE -f -n 50"
fi
