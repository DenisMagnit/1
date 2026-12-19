import asyncio
import logging
import os
import sys
import time

from .bot import App
from .config import Settings


def main() -> None:
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s: %(message)s")
    logging.getLogger("httpx").setLevel(logging.WARNING)
    settings = Settings.from_env()
    if os.environ.get("AMVERA") == "1":
        # При перезапуске на Amvera старая копия живёт ещё пару секунд — даём ей завершиться,
        # чтобы Telegram не ругался на два одновременных getUpdates.
        time.sleep(3)
    if not settings.route_path.exists():
        logging.info("Нет геометрии трассы — собираю из OpenStreetMap (несколько минут)…")
        from tools import build_route
        sys.argv = [sys.argv[0]]
        build_route.main()
    asyncio.run(App(settings).run())


if __name__ == "__main__":
    main()
