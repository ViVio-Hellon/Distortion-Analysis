"""ログ(日ごとのファイル。`<データフォルダ>/logs/aimtool_<PC>_YYYYMMDD.log`)。"""
from __future__ import annotations

import datetime as dt
import itertools
import logging
import os
import threading

from . import config

_counter = itertools.count(1)
_lock = threading.Lock()
_configured = False


class _OpFilter(logging.Filter):
    def filter(self, record: logging.LogRecord) -> bool:
        if not hasattr(record, "op"):
            record.op = ""
        return True


class DailyFileHandler(logging.Handler):
    """日付が変わったら新しいファイルに書く。"""

    def __init__(self) -> None:
        super().__init__()
        self._day = ""
        self._fh: logging.FileHandler | None = None

    def emit(self, record: logging.LogRecord) -> None:
        day = dt.date.today().strftime("%Y%m%d")
        with _lock:
            if day != self._day or self._fh is None:
                if self._fh:
                    self._fh.close()
                pc = os.environ.get("COMPUTERNAME", "pc")
                path = os.path.join(config.log_dir(), f"aimtool_{pc}_{day}.log")
                self._fh = logging.FileHandler(path, encoding="utf-8")
                self._fh.setFormatter(self.formatter)
                self._day = day
            self._fh.emit(record)


def get_logger(name: str) -> logging.Logger:
    global _configured
    root = logging.getLogger("aimtool")
    if not _configured:
        with _lock:
            if not _configured:
                h = DailyFileHandler()
                h.setFormatter(logging.Formatter("%(asctime)s | %(name)s | %(levelname)s | [%(op)s] %(message)s"))
                h.addFilter(_OpFilter())
                root.addHandler(h)
                root.setLevel(logging.INFO)
                root.propagate = False
                _configured = True
    return root.getChild(name)


def new_op_id() -> str:
    return f"{dt.datetime.now():%H%M%S}-{next(_counter):04d}"
