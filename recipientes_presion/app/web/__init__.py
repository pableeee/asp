from flask import Flask
from app.database import init_db


def create_app():
    app = Flask(__name__, template_folder="templates", static_folder="static")
    app.secret_key = "recipientes-presion-sf"

    init_db()

    from app.web.routes.modelos import bp as modelos_bp
    from app.web.routes.empresas import bp as empresas_bp
    from app.web.routes.componentes import bp as componentes_bp
    from app.web.routes.inspeccion import bp as inspeccion_bp
    from app.web.routes.reportes import bp as reportes_bp
    from app.web.routes.herramientas import bp as herramientas_bp

    app.register_blueprint(modelos_bp)
    app.register_blueprint(empresas_bp)
    app.register_blueprint(componentes_bp)
    app.register_blueprint(inspeccion_bp)
    app.register_blueprint(reportes_bp)
    app.register_blueprint(herramientas_bp)

    return app
