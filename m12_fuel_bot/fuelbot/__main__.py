import asyncio
import logging
import sys

from .bot import App
from .config import Settings


def main() -> None:
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s: %(message)s")
    logging.getLogger("httpx").setLevel(logging.WARNING)
    settings = Settings.from_env()
    if not settings.route_path.exists():
        logging.info("Нет геометрии трассы — собираю из OpenStreetMap (несколько минут)…")
        from tools import build_route
        sys.argv = [sys.argv[0]]
        build_route.main()
    asyncio.run(App(settings).run())


if __name__ == "__main__":
    main()
