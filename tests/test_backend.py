import io, os, sys
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from pptx import Presentation
from pptx.util import Inches
from app import app
from services.lyrics_processor import process_lyrics

HERE = os.path.dirname(__file__)
SAMPLE = open(os.path.join(HERE, "sample_lyrics.txt"), encoding="utf-8").read()
c = app.test_client()


def test_health():
    assert c.get("/api/health").json["status"] == "ok"


def test_two_stanzas_unicode_preserved():
    r = process_lyrics(SAMPLE)
    assert r["valid"] and r["stanza_count"] == 2
    assert r["stanzas"][0]["tamil"][0] == "கர்த்தரின் சித்தம் செய்திட நித்தம்"
    assert r["stanzas"][1]["tanglish"][1] == "Endrum Enakkavar Aadharave"


def test_invalid_stanza_reported_not_dropped():
    r = process_lyrics(SAMPLE + "\n\nஒரு வரி\nஇரண்டு\nOru vari\n")
    assert not r["valid"] and r["stanza_count"] == 3 and "Stanza 3" in r["errors"][0]


def test_extra_blank_lines_and_crlf():
    r = process_lyrics(SAMPLE.replace("\n\n", "\r\n\r\n\r\n"))
    assert r["valid"] and r["stanza_count"] == 2


def test_generate_pptx():
    r = c.post("/api/generate", json={"title": "Kartharin Siththam", "lyrics": SAMPLE})
    assert r.status_code == 200
    assert "Kartharin_Siththam_WorshipFlow.pptx" in r.headers["Content-Disposition"]
    prs = Presentation(io.BytesIO(r.data))
    assert len(prs.slides) == 2
    assert abs(prs.slide_width / prs.slide_height - 16 / 9) < 0.001
    assert prs.slide_width == Inches(13.333)
    names = [sh.name for sh in prs.slides[0].shapes]
    assert "Church Logo" in names and "Tamil Lyrics" in names
    tam = [sh for sh in prs.slides[0].shapes if sh.name == "Tamil Lyrics"][0]
    assert tam.text_frame.paragraphs[0].text == "கர்த்தரின் சித்தம் செய்திட நித்தம்"
    with open("/tmp/sample.pptx", "wb") as f:
        f.write(r.data)


def test_generate_rejects_invalid():
    r = c.post("/api/generate", json={"title": "x", "lyrics": "one\ntwo\nthree"})
    assert r.status_code == 422 and r.json["errors"]


def test_logo_hidden_and_settings_clamped():
    r = c.post("/api/generate", json={"title": "t", "lyrics": SAMPLE,
                                      "settings": {"show_logo": False, "tamil_size": 9999, "background": "zzz"}})
    prs = Presentation(io.BytesIO(r.data))
    assert "Church Logo" not in [s.name for s in prs.slides[0].shapes]


def test_long_line_autofit():
    long = "அ" * 80 + "\nஇ\n" + "Long " * 30 + "\nShort"
    j = c.post("/api/validate", json={"lyrics": long}).json
    assert j["slides"][0]["tamil_size"] < 48


def test_validate_endpoint():
    j = c.post("/api/validate", json={"lyrics": SAMPLE}).json
    assert j["valid"] and len(j["slides"]) == 2


def test_latha_long_line_fits_slide_width():
    j = c.post("/api/validate", json={"lyrics": SAMPLE}).json
    sl = j["slides"][1]
    longest = max(len([ch for ch in l if ch != "\u0BCD"]) for l in sl["tamil"])
    assert longest * 0.81 * sl["tamil_size"] <= 13.333 * 72 - 72  # measured Latha width


def test_all_themes_generate_with_colors():
    from services.layout import THEMES
    assert len(THEMES) == 10
    for th in THEMES:
        st = {"theme": th["id"], **{k: th[k] for k in ("background", "accent", "text_color", "logo_color")}}
        r = c.post("/api/generate", json={"title": th["id"], "lyrics": SAMPLE, "settings": st})
        assert r.status_code == 200
        prs = Presentation(io.BytesIO(r.data))
        assert str(prs.slides[0].background.fill.fore_color.rgb) == th["background"]
        with open(f"/tmp/theme_{th['id']}.pptx", "wb") as f:
            f.write(r.data)


def test_long_stanzas_split_into_2_line_slides():
    long = open(os.path.join(HERE, "sample_lyrics_long.txt"), encoding="utf-8").read()
    r = process_lyrics(long)
    assert r["valid"] and r["stanza_count"] == 9 and r["slide_count"] == 12 and not r["warnings"]
    s1, s2 = r["stanzas"][0], r["stanzas"][1]
    assert s1["tamil"] == ["வாக்குத்தத்தங்கள் கிறிஸ்துவுக்குள்ளே", "ஆம் என்று இருக்கின்றதே"]
    assert s1["tanglish"][0].startswith("Vaakkuththaththangal Kiristhuvukkulle")
    assert s2["tamil"][0].startswith("வாக்குத்தத்தங்கள் நம்") and s2["tanglish"][1] == "Aamen endrum irukkinradhe"
    resp = c.post("/api/generate", json={"title": "Vaakkuththaththangal", "lyrics": long})
    prs = Presentation(io.BytesIO(resp.data))
    assert len(prs.slides) == 12
    for sl in prs.slides:
        shapes = {sh.name: sh for sh in sl.shapes}
        assert len(shapes["Tamil Lyrics"].text_frame.paragraphs) == 2
        assert len(shapes["Tanglish Lyrics"].text_frame.paragraphs) == 2
    with open("/tmp/long.pptx", "wb") as f:
        f.write(resp.data)


def test_six_line_stanza_is_error():
    r = process_lyrics("அ\nஆ\nஇ\nA\nB\nC")
    assert not r["valid"] and "6 lines" in r["errors"][0]


def test_two_four_eight_line_stanzas_together():
    two = "ஆமேன் ஆமேன்\nAamen Aamen"
    four = "அ\nஆ\nA\nB"
    eight = "அ\nஆ\nஇ\nஈ\nA\nB\nC\nD"
    r = process_lyrics(f"{two}\n\n{four}\n\n{eight}")
    assert r["valid"] and r["stanza_count"] == 3 and r["slide_count"] == 4
    sl = r["stanzas"]
    assert [len(x["tamil"]) for x in sl] == [1, 2, 2, 2] and [len(x["tanglish"]) for x in sl] == [1, 2, 2, 2]
    assert sl[3]["tamil"] == ["இ", "ஈ"] and sl[3]["tanglish"] == ["C", "D"]
    resp = c.post("/api/generate", json={"title": "mix", "lyrics": f"{two}\n\n{four}\n\n{eight}"})
    prs = Presentation(io.BytesIO(resp.data))
    assert len(prs.slides) == 4
    first = {sh.name: sh for sh in prs.slides[0].shapes}
    assert len(first["Tamil Lyrics"].text_frame.paragraphs) == 1
    with open("/tmp/mix.pptx", "wb") as f:
        f.write(resp.data)
