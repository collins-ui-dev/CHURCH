import os

from flask import Flask, jsonify
from flask_cors import CORS

from routes.api import api


def create_app():
    app = Flask(__name__)
    origins = os.environ.get("CORS_ORIGINS", "http://localhost:5173,http://127.0.0.1:5173").split(",")
    CORS(app, origins=origins, expose_headers=["Content-Disposition", "X-Slide-Count"])
    app.register_blueprint(api)

    @app.errorhandler(404)
    def nf(_):
        return jsonify(error="Not found."), 404

    @app.errorhandler(500)
    def err(_):
        return jsonify(error="Server error."), 500

    return app


app = create_app()

if __name__ == "__main__":
    app.run(host="127.0.0.1", port=int(os.environ.get("PORT", 5000)),
            debug=os.environ.get("FLASK_DEBUG") == "1")
