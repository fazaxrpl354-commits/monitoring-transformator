from flask import Flask

from .config import BASE_DIR, SECRET_KEY
from .db import init_db
from .routes import register_blueprints
from .services import WARNA, status_waktu


def create_app():
    # root proyek ada di luar package -> tunjuk folder templates/ & static/ di root
    app = Flask(__name__,
                template_folder=str(BASE_DIR / "templates"),
                static_folder=str(BASE_DIR / "static"))
    app.secret_key = SECRET_KEY
    app.config.update(SESSION_COOKIE_HTTPONLY=True, SESSION_COOKIE_SAMESITE="Lax")
    app.jinja_env.filters["nz"] = lambda v, u="": "-" if v is None else f"{v:g} {u}".strip() if isinstance(v, float) else f"{v} {u}".strip()

    @app.context_processor
    def inject_status():
        return {"W": WARNA, "sw": status_waktu}

    register_blueprints(app)
    init_db()
    return app
