from . import advanced, config, main, merge, split


def register_routes(app):
    app.register_blueprint(main.bp)
    app.register_blueprint(config.bp)
    app.register_blueprint(split.bp)
    app.register_blueprint(merge.bp)
    app.register_blueprint(advanced.bp)
