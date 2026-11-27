from . import api, auth, dashboard, excel, monitoring, transformator


def register_blueprints(app):
    app.register_blueprint(auth.bp)
    app.register_blueprint(dashboard.bp)
    app.register_blueprint(monitoring.bp)
    app.register_blueprint(transformator.bp)
    app.register_blueprint(excel.bp)
    app.register_blueprint(api.bp)
