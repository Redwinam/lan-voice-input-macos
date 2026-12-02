"""静态前端资源的 HTTP 路由。"""

from flask import send_file
from flask import abort


def register_frontend(app, resource_path):
    @app.route("/frontend/<name>")
    def asset(name):
        if name not in {*(f"style{i}.css" for i in range(1, 4)),
                        *(f"app{i}.js" for i in range(1, 5))}:
            abort(404)
        response = send_file(resource_path("frontend/" + name))
        response.headers["Cache-Control"] = "no-store"
        return response

    @app.route("/")
    def index():
        response = send_file(resource_path("index.html"))
        response.headers["Cache-Control"] = "no-cache, no-store, must-revalidate"
        response.headers["Pragma"] = "no-cache"
        response.headers["Expires"] = "0"
        return response
