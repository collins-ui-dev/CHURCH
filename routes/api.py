import re
import unicodedata

from flask import Blueprint, jsonify, request, send_file

from services import layout as L
from services.lyrics_processor import process_lyrics
from services.ppt_generator import generate_pptx

api = Blueprint("api", __name__, url_prefix="/api")
PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
MAX_LYRICS = 50_000


def safe_filename(title):
    t = unicodedata.normalize("NFC", (title or "").strip())
    t = re.sub(r"[^\w\- ]+", "", t, flags=re.UNICODE)
    t = re.sub(r"\s+", "_", t).strip("_")[:80] or "Song"
    return f"{t}_WorshipFlow.pptx"


def _payload():
    data = request.get_json(silent=True)
    if not isinstance(data, dict):
        return None, (jsonify(error="Request body must be JSON."), 400)
    lyrics = data.get("lyrics", "")
    if not isinstance(lyrics, str) or len(lyrics) > MAX_LYRICS:
        return None, (jsonify(error="Lyrics are missing or too long."), 400)
    return data, None


@api.get("/health")
def health():
    return jsonify(status="ok", app="WorshipFlow")


@api.get("/defaults")
def defaults():
    return jsonify(defaults=L.DEFAULTS, tamil_fonts=L.TAMIL_FONTS, latin_fonts=L.LATIN_FONTS,
                   limits=L.LIMITS, layout=L.layout_info())


@api.post("/validate")
def validate():
    data, err = _payload()
    if err:
        return err
    result = process_lyrics(data["lyrics"])
    settings = L.sanitize_settings(data.get("settings"))
    result["slides"] = [L.layout_stanza(s, settings) for s in result["stanzas"]]
    del result["stanzas"]
    return jsonify(result)


@api.post("/generate")
def generate():
    data, err = _payload()
    if err:
        return err
    result = process_lyrics(data["lyrics"])
    if not result["valid"]:
        return jsonify(error="Lyrics are not valid.", errors=result["errors"]), 422
    title = str(data.get("title") or "").strip()
    try:
        buf = generate_pptx(title, result["stanzas"], data.get("settings"))
    except Exception:  # never leak internal paths
        return jsonify(error="Could not generate the presentation. Please try again."), 500
    resp = send_file(buf, mimetype=PPTX_MIME, as_attachment=True, download_name=safe_filename(title))
    resp.headers["X-Slide-Count"] = str(len(result["stanzas"]))
    return resp
