"""静态前端资源的 HTTP 路由。"""

from flask import send_file


def register_frontend(app, resource_path):
    @app.route("/")
    def index():
        response = send_file(resource_path("index.html"))
        response.headers["Cache-Control"] = "no-cache, no-store, must-revalidate"
        response.headers["Pragma"] = "no-cache"
        response.headers["Expires"] = "0"
        return response
