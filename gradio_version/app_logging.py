# app_logging.py
# -*- coding: utf-8 -*-

import datetime
import faulthandler
import logging
import os
import sys
import threading
import time
from pathlib import Path

_LOG_PATH = None
_LOG_FILE = None


class _Tee:
    """
    Дублирует вывод в консоль и в лог-файл.
    """

    def __init__(self, original_stream, fileobj):
        self.original = original_stream
        self.fileobj = fileobj
        self.lock = threading.Lock()

    def write(self, data):
        if isinstance(data, bytes):
            data = data.decode("utf-8", "replace")
        else:
            data = str(data)

        with self.lock:
            try:
                self.original.write(data)
                self.original.flush()
            except Exception:
                pass

            try:
                self.fileobj.write(data)
                self.fileobj.flush()
            except Exception:
                pass

    def flush(self):
        try:
            self.original.flush()
        except Exception:
            pass

        try:
            self.fileobj.flush()
        except Exception:
            pass

    def isatty(self):
        try:
            return self.original.isatty()
        except Exception:
            return False

    def fileno(self):
        return self.original.fileno()

    def writable(self):
        return True

    @property
    def encoding(self):
        return getattr(self.original, "encoding", "utf-8") or "utf-8"

    @property
    def errors(self):
        return getattr(self.original, "errors", "replace") or "replace"


def get_data_dir(base_dir):
    """
    Возвращает папку, куда можно писать логи/отчёты.

    Сначала пробуем папку рядом с exe.
    Если туда писать нельзя — пишем в %LOCALAPPDATA%/InventorUpdater.
    """
    base_dir = Path(base_dir)

    candidates = [
        base_dir,
        Path(os.environ.get("LOCALAPPDATA", str(base_dir))) / "InventorUpdater",
        Path.home() / ".inventor_updater",
    ]

    for candidate in candidates:
        try:
            candidate.mkdir(parents=True, exist_ok=True)
            test_file = candidate / f".write_test_{os.getpid()}"
            test_file.write_text("ok", encoding="utf-8")
            test_file.unlink()
            return candidate
        except Exception:
            pass

    return base_dir


def _excepthook(exc_type, exc_value, exc_tb):
    logging.critical(
        "Необработанное исключение",
        exc_info=(exc_type, exc_value, exc_tb),
    )


def setup_logging(base_dir, app_name="App"):
    """
    Создаёт лог-файл и дублирует stdout/stderr в этот файл.
    Вызывать как можно раньше.
    """
    global _LOG_PATH, _LOG_FILE

    if _LOG_PATH is not None:
        return _LOG_PATH

    data_dir = get_data_dir(base_dir)
    logs_dir = data_dir / "logs"
    logs_dir.mkdir(parents=True, exist_ok=True)

    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    _LOG_PATH = logs_dir / f"{app_name}_{ts}.log"

    _LOG_FILE = open(
        _LOG_PATH,
        "a",
        encoding="utf-8",
        errors="replace",
        buffering=1,
    )

    try:
        for stream in (sys.stdout, sys.stderr):
            stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

    sys.stdout = _Tee(sys.stdout, _LOG_FILE)
    sys.stderr = _Tee(sys.stderr, _LOG_FILE)

    try:
        faulthandler.enable(file=_LOG_FILE, all_threads=True)
    except Exception:
        pass

    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        handlers=[logging.StreamHandler(sys.stdout)],
    )

    sys.excepthook = _excepthook

    try:
        (data_dir / "latest_log.txt").write_text(
            str(_LOG_PATH),
            encoding="utf-8",
        )
    except Exception:
        pass

    logging.info("Лог-файл: %s", _LOG_PATH)

    return _LOG_PATH


def pause_console(message="Нажмите Enter для выхода..."):
    try:
        print(message)
        input()
    except Exception:
        try:
            print("Консоль недоступна. Ожидание 10 секунд...")
            time.sleep(10)
        except Exception:
            pass