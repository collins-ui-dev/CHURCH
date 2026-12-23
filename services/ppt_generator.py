"""Build the .pptx with python-pptx (editable, native text boxes)."""
import io
import os
from functools import lru_cache

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Inches, Pt

from . import layout as L

LOGO_PATH = os.path.join(os.path.dirname(__file__), "..", "assets", "church-logo.png")


@lru_cache(maxsize=32)
def tinted_logo(hex_color):
    """The logo is a white, transparent PNG; recolour it for the chosen theme."""
    from PIL import Image
    src = Image.open(LOGO_PATH).convert("RGBA")
    out = Image.new("RGBA", src.size, tuple(int(hex_color[i:i + 2], 16) for i in (0, 2, 4)) + (0,))
    out.putalpha(src.getchannel("A"))
    buf = io.BytesIO()
    out.save(buf, "PNG")
    return buf.getvalue()


def _rgb(hex_):
    return RGBColor.from_string(hex_.upper())


def _style_run(run, font, size, color, bold=False, tamil=False, spacing=None):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = _rgb(color)
    run.font.name = font  # latin typeface
    rPr = run._r.get_or_add_rPr()
    # complex-script (Tamil) typeface so PowerPoint picks the right font
    from pptx.oxml.ns import qn
    from lxml import etree
    for tag in ("a:cs",):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", font)
    if tamil:
        rPr.set("lang", "ta-IN")
    if spacing:
        rPr.set("spc", str(spacing))


def _textbox(slide, x, y, w, h, anchor=MSO_ANCHOR.TOP, wrap=True):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.word_wrap = wrap
    tf.vertical_anchor = anchor
    return tb, tf


def _fix_bodypr(tf):
    """No auto-resize so geometry stays exactly as designed."""
    from pptx.enum.text import MSO_AUTO_SIZE
    tf.auto_size = MSO_AUTO_SIZE.NONE


def generate_pptx(title, stanzas, settings):
    s = L.sanitize_settings(settings)
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(L.SLIDE_W), Inches(L.SLIDE_H)
    prs.core_properties.title = title or "Worship Lyrics"
    prs.core_properties.author = "WorshipFlow – Philadelphia Church, KGF"
    blank = prs.slide_layouts[6]
    H = L.HEADER
    gold, cream = s["accent"], s["text_color"]

    for stanza in stanzas:
        info = L.layout_stanza(stanza, s)
        slide = prs.slides.add_slide(blank)
        bg = slide.background.fill
        bg.solid()
        bg.fore_color.rgb = _rgb(s["background"])

        # ---- header ----
        name_x = H["logo_x"]
        if s["show_logo"]:
            logo_w = H["logo_h"] * L.LOGO_ASPECT
            pic = slide.shapes.add_picture(io.BytesIO(tinted_logo(s["logo_color"])), Inches(H["logo_x"]), Inches(H["logo_y"]),
                                           height=Inches(H["logo_h"]))
            pic.name = "Church Logo"
            name_x = H["logo_x"] + logo_w + 0.25
        tb, tf = _textbox(slide, 0, H["logo_y"], L.SLIDE_W, H["logo_h"], MSO_ANCHOR.MIDDLE, wrap=False)
        tb.name = "Church Name"
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = L.CHURCH_NAME
        _style_run(r, H["name_font"], H["name_size"], gold, bold=True, spacing=100)
        p2 = tf.add_paragraph(); p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run(); r2.text = L.CHURCH_SUBTITLE
        _style_run(r2, H["sub_font"], H["sub_size"], cream, spacing=200)
        _fix_bodypr(tf)

        rule = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(H["logo_x"]), Inches(H["rule_y"]),
                                      Inches(L.SLIDE_W - 2 * H["logo_x"]), Inches(H["rule_h"]))
        rule.name = "Header Rule"
        rule.fill.solid(); rule.fill.fore_color.rgb = _rgb(gold); rule.line.fill.background()

        # ---- lyrics ----
        for key, font, tamil in (("tamil", s["tamil_font"], True), ("tanglish", s["tanglish_font"], False)):
            b = info["boxes"][key]
            tb, tf = _textbox(slide, b["x"], b["y"], b["w"], b["h"], wrap=False)
            tb.name = "Tamil Lyrics" if tamil else "Tanglish Lyrics"
            for i, line in enumerate(stanza[key]):
                p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                p.alignment = PP_ALIGN.CENTER
                p.line_spacing = s["line_spacing"]
                run = p.add_run(); run.text = line
                _style_run(run, font, info[f"{key}_size"], gold if tamil else cream,
                           bold=False, tamil=tamil)
            _fix_bodypr(tf)

    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf
