import os
from pathlib import Path
from flask import Flask
from flask_sqlalchemy import SQLAlchemy

BASE_DIR = Path(__file__).resolve().parent.parent

db = SQLAlchemy()


def create_app() -> Flask:
    app = Flask(__name__, template_folder=str(BASE_DIR / "templates"),
                static_folder=str(BASE_DIR / "static"))

    app.config["SECRET_KEY"] = "jjbaby-secret-2026"
    default_uri = f"sqlite:///{BASE_DIR / 'data' / 'conversion.db'}"
    app.config["SQLALCHEMY_DATABASE_URI"] = os.environ.get("DATABASE_URL", default_uri)
    app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
    app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50 MB

    db.init_app(app)

    from app.routes import bp
    app.register_blueprint(bp)

    with app.app_context():
        db.create_all()
        from app.catalog_sync import sync_product_codes
        sync_product_codes(db.engine, BASE_DIR / "converters" / "legacy_skus.json")

    return app
