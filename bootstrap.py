# bootstrap.py
# -*- coding: utf-8 -*-

import sys
import traceback
from pathlib import Path


def _base_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def _write_fallback_log(base_dir: Path, text: str) -> Path:
    import datetime

    try:
        base_dir.mkdir(parents=True, exist_ok=True)
    except Exception:
        base_dir = Path.cwd()

    path = base_dir / f"startup_crash_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"

    try:
        path.write_text(text, encoding="utf-8", errors="replace")
    except Exception:
        pass

    return path


def main() -> int:
    base_dir = _base_dir()
    log_path = None

    try:
        from app_logging import setup_logging

        log_path = setup_logging(base_dir, "InventorUpdater")
    except Exception:
        log_path = _write_fallback_log(base_dir, traceback.format_exc())
        print("Не удалось создать лог-файл. Ошибка сохранена здесь:", log_path)

        try:
            input("Нажмите Enter для выхода...")
        except Exception:
            import time

            time.sleep(10)

        return 1

    try:
        import app

        app.run()
        return 0

    except SystemExit as exc:
        code = exc.code
        return int(code) if isinstance(code, int) else 0

    except Exception:
        import logging

        logging.exception("Критическая ошибка приложения")
        print("Критическая ошибка приложения. Подробности в логе:", log_path)
        return 1

    finally:
        try:
            input("Нажмите Enter для выхода...")
        except Exception:
            import time

            time.sleep(10)


if __name__ == "__main__":
    sys.exit(main())