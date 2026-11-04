"""ルート共通の部品(引数の読み取り・業務エラーの変換)。"""
from __future__ import annotations

import functools
from typing import Any, Callable

from flask import request

from inspection_tool.hyoudai_service import HyoudaiError
from inspection_tool.jyouban import JyoubanError
from inspection_tool.report_service import ReportError
from inspection_tool.shikake_service import ShikakeError
from inspection_tool.workspace import Refused

from .. import ApiError


def arg(name: str, default: str = "") -> str:
    v = request.args.get(name)
    if v is None and request.is_json:
        v = (request.get_json(silent=True) or {}).get(name)
    return default if v is None else str(v)


def body() -> dict[str, Any]:
    return request.get_json(silent=True) or {}


def flag(name: str, default: bool = False) -> bool:
    v = request.args.get(name)
    if v is None:
        b = body().get(name)
        if b is None:
            return default
        return bool(b) if not isinstance(b, str) else b in ("1", "true", "on")
    return v in ("1", "true", "on")


def lot_args() -> tuple[str, str, str, bool]:
    """folder, lot, plate, test(テスト材)"""
    b = body()
    get = lambda k: str(request.args.get(k, b.get(k, "")) or "")
    test = request.args.get("test", b.get("test", "0"))
    return get("folder"), get("lot"), get("plate"), str(test) in ("1", "true", "on", "True")


def refusals(fn: Callable) -> Callable:
    """業務上の断り(Refused)を API のエラーに変える。"""
    @functools.wraps(fn)
    def wrapper(*a: Any, **kw: Any) -> Any:
        try:
            return fn(*a, **kw)
        except Refused as e:
            raise ApiError(e.message, e.status, e.code)
        except (ReportError, ShikakeError, HyoudaiError) as e:
            raise ApiError(str(e), e.status, e.code)
        except JyoubanError:
            # JYOUBAN.csv に歪(HIZUMI)の部分が無い。想定外のエラーではないので、短く知らせる
            raise ApiError("データがありません", 422, "no_data")
    return wrapper
