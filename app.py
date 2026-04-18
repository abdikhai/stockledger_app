import os
from flask import Flask
from extensions import db, login_manager


def create_app():
    app = Flask(__name__)

    # ── Config ──────────────────────────────────────────
    BASE_DIR = os.path.abspath(os.path.dirname(__file__))
    app.config.update(
        SECRET_KEY=os.environ.get("SECRET_KEY", "stockledger-secret-key-change-in-production"),
        SQLALCHEMY_DATABASE_URI=os.environ.get(
            "DATABASE_URL",
            f"sqlite:///{os.path.join(BASE_DIR, 'ledger.db')}"
        ),
        SQLALCHEMY_TRACK_MODIFICATIONS=False,
        UPLOAD_FOLDER=os.path.join(BASE_DIR, "uploads"),
        OUTPUT_FOLDER=os.path.join(BASE_DIR, "outputs"),
        MAX_CONTENT_LENGTH=50 * 1024 * 1024,  # 50 MB max upload
    )

    # Ensure folders exist
    os.makedirs(app.config["UPLOAD_FOLDER"], exist_ok=True)
    os.makedirs(app.config["OUTPUT_FOLDER"], exist_ok=True)

    # ── Extensions ──────────────────────────────────────
    db.init_app(app)
    login_manager.init_app(app)

    # ── Blueprints ──────────────────────────────────────
    from auth.routes import auth_bp
    from dashboard.routes import dashboard_bp
    app.register_blueprint(auth_bp)
    app.register_blueprint(dashboard_bp)

    # ── DB Init ─────────────────────────────────────────
    with app.app_context():
        db.create_all()

    return app


if __name__ == "__main__":
    app = create_app()
    app.run(debug=True, port=5000)
