"""ルートの登録。"""
from __future__ import annotations

from flask import Flask


def register(app: Flask) -> None:
    from . import api, diag, pages, reports, system
    app.register_blueprint(system.bp)
    app.register_blueprint(diag.bp)
    app.register_blueprint(pages.bp)
    app.register_blueprint(api.bp)
    app.register_blueprint(reports.bp)
