"""Build the Bridge2AI image templates as PowerPoint files.

Backgrounds are native PowerPoint shapes (a gradient slide background plus gradient circles),
so anyone can recolor them in PowerPoint: Format Background for the gradient, Shape Fill for the circles.

Run: python3 build_pptx.py        (needs python-pptx and lxml)
"""
import os
from lxml import etree
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "..", "templates", "pptx")
PHOTO = os.path.join(HERE, "..", "assets", "template-backgrounds", "photo-placeholder.png")

NAVY = "141C69"
SNOW = "F6F9FB"
SANS = "Source Sans 3"
SERIF = "EB Garamond"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
SLIDE_W = 12192000  # 13.333 in


def hexrgb(t):
    return "%02X%02X%02X" % tuple(t)


def grad_xml(stops, ang):
    """stops: [(pos 0-100, (r,g,b) or hex, alpha 0-100)], ang: degrees clockwise from left->right."""
    gs = ""
    for pos, col, alpha in stops:
        c = col if isinstance(col, str) else hexrgb(col)
        a = "" if alpha >= 100 else f'<a:alpha val="{int(alpha * 1000)}"/>'
        gs += f'<a:gs pos="{int(pos * 1000)}"><a:srgbClr val="{c}">{a}</a:srgbClr></a:gs>'
    return etree.fromstring(
        f'<a:gradFill xmlns:a="{A}" rotWithShape="1"><a:gsLst>{gs}</a:gsLst>'
        f'<a:lin ang="{int(ang * 60000)}" scaled="0"/></a:gradFill>'
    )


class Frame:
    """One slide with px coordinates from the original design."""

    def __init__(self, prs, frame_w_px, frame_h_px):
        self.k = SLIDE_W / frame_w_px
        self.slide = prs.slides.add_slide(prs.slide_layouts[6])
        self.shapes = self.slide.shapes

    def e(self, px):
        return Emu(int(round(px * self.k)))

    def pt(self, px):
        return Pt(round(px * self.k / 12700, 1))

    def background(self, stops, ang):
        bg = self.slide.background
        bg.fill.solid()
        bgpr = bg._cSld.find(f"{{{P}}}bg").find(f"{{{P}}}bgPr")
        old = bgpr.find(f"{{{A}}}solidFill")
        bgpr.replace(old, grad_xml(stops, ang))

    def circle(self, name, cx, cy, r, stops, ang=315):
        sp = self.shapes.add_shape(MSO_SHAPE.OVAL, self.e(cx - r), self.e(cy - r), self.e(2 * r), self.e(2 * r))
        sp.name = name
        spPr = sp._element.spPr
        for tag in ("solidFill", "gradFill", "ln"):
            for el in spPr.findall(f"{{{A}}}{tag}"):
                spPr.remove(el)
        geom = spPr.find(f"{{{A}}}prstGeom")
        geom.addnext(grad_xml(stops, ang))
        spPr.append(etree.fromstring(f'<a:ln xmlns:a="{A}"><a:noFill/></a:ln>'))
        # drop the theme style reference so no shadow or outline appears
        st = sp._element.find(f"{{{P}}}style")
        if st is not None:
            sp._element.remove(st)
        return sp

    def dot(self, name, cx, cy, w, h, color):
        sp = self.shapes.add_shape(MSO_SHAPE.OVAL, self.e(cx - w / 2), self.e(cy - h / 2), self.e(w), self.e(h))
        sp.name = name
        sp.fill.solid(); sp.fill.fore_color.rgb = RGBColor.from_string(color)
        sp.line.fill.background()
        st = sp._element.find(f"{{{P}}}style")
        if st is not None:
            sp._element.remove(st)

    def text(self, name, paras, x, y, w, h, font, color, size_px, align="left", valign="middle", line=1.0):
        tb = self.shapes.add_textbox(self.e(x), self.e(y), self.e(w), self.e(h))
        tb.name = name
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}[valign]
        if isinstance(paras, str):
            paras = [paras]
        for i, t in enumerate(paras):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}[align]
            p.line_spacing = line
            r = p.add_run(); r.text = t
            r.font.name = font; r.font.bold = True; r.font.size = self.pt(size_px)
            r.font.color.rgb = RGBColor.from_string(color)

    def photo(self, x, y, w, h):
        pic = self.shapes.add_picture(PHOTO, self.e(x), self.e(y), self.e(w), self.e(h))
        pic.name = "Speaker photo"
        pic._element.nvPicPr.cNvPr.set("descr", "Speaker photo. Right-click, Change Picture.")
        return pic


def new_prs(frame_w, frame_h, title):
    prs = Presentation()
    prs.slide_width = Emu(SLIDE_W)
    prs.slide_height = Emu(int(round(SLIDE_W * frame_h / frame_w)))
    prs.core_properties.title = title
    prs.core_properties.author = "Bridge2AI"
    return prs


# ───────────────────────── tones for the PR banner ─────────────────────────
# bg = left / middle / right gradient stops; d = circle base colors (top-left, top-right, bottom)
TONES = [
    ("Periwinkle", (177, 185, 245), (195, 193, 237), (190, 192, 241), [(100, 115, 228)] * 3),
    ("Sky",        (198, 229, 254), (196, 224, 246), (190, 214, 238), [(110, 178, 236)] * 3),
    ("Violet",     (216, 181, 246), (230, 211, 249), (225, 207, 251), [(176, 120, 236)] * 3),
    ("Blue",       (174, 210, 254), (180, 216, 255), (159, 203, 255), [(100, 165, 255)] * 3),
    ("Cyan",       (193, 234, 254), (193, 231, 255), (169, 216, 255), [(120, 200, 255)] * 3),
    ("Mint",       (190, 238, 242), (188, 228, 235), (169, 206, 232), [(105, 208, 226), (100, 155, 208), (110, 206, 226)]),
]


def pr_circles(f, d):
    # (name, cx, cy, r) from the design; strong color at bottom-left fading to transparent at top-right
    for (name, cx, cy, r), col in zip(
        [("Circle top-left", 108, -50, 150), ("Circle top-right", 1107, 83, 150), ("Circle bottom", 577, 375, 150)], d
    ):
        f.circle(name, cx, cy, r, [(0, col, 55), (70, col, 14), (100, col, 4)], 315)


def pr_banner():
    prs = new_prs(1200, 400, "Bridge2AI - PR Banner")
    for name, L, M, R, d in TONES:
        f = Frame(prs, 1200, 400)
        f.background([(0, L, 100), (50, M, 100), (100, R, 100)], 0)
        pr_circles(f, d)
        f.text("Title", "Headline Goes Here: Add a Short Subtitle If Needed", 177, 120, 846, 160, SANS, NAVY, 36, "center")
    # variant with photo: tone Periwinkle, title on the left
    name, L, M, R, d = TONES[0]
    f = Frame(prs, 1200, 400)
    f.background([(0, L, 100), (50, M, 100), (100, R, 100)], 0)
    pr_circles(f, d)
    f.photo(660, 0, 514, 400)
    f.text("Title", "Headline Goes Here: Add a Short Subtitle If Needed", 61, 60, 520, 280, SANS, NAVY, 40, "left")
    prs.save(os.path.join(OUT, "B2AI-PR-Banner.pptx"))


def term_of_the_month():
    prs = new_prs(1200, 400, "Bridge2AI - Term of the Month")
    f = Frame(prs, 1200, 400)
    f.background([(0, (56, 72, 195), 100), (42, (124, 132, 215), 100), (100, (96, 152, 214), 100)], 0)
    f.circle("Circle top", 696, 8, 137, [(0, (36, 62, 190), 85), (100, (140, 175, 228), 10)], 315)
    f.circle("Circle bottom right", 1005, 327, 209, [(0, (38, 84, 200), 85), (100, (140, 160, 228), 10)], 315)
    for r, cy in enumerate([283, 302, 321, 343]):
        for c, cx in enumerate([71, 98, 125, 152, 181]):
            f.dot(f"Dot {r + 1}-{c + 1}", cx, cy, 10, 11, "CFEEFF")
    f.text("Label - TERM OF THE MONTH", "TERM OF THE MONTH", 628, 33, 500, 40, SERIF, SNOW, 24, "right")
    f.text("Term", "Term Name Goes Here", 70, 120, 1060, 126, SANS, SNOW, 54, "center")
    f.text("Month and year", "Month Year", 360, 279, 480, 48, SERIF, SNOW, 24, "center")
    prs.save(os.path.join(OUT, "B2AI-Term-of-the-Month.pptx"))


def elsi_16x9():
    prs = new_prs(2560, 1440, "Bridge2AI - ELSI Blog Cover 16:9")
    f = Frame(prs, 2560, 1440)
    f.background([(0, (221, 228, 251), 100), (50, (243, 235, 247), 100), (100, (190, 205, 240), 100)], 20)
    f.circle("Circle top-left", 435, 0, 472, [(0, (160, 188, 250), 70), (100, (200, 228, 255), 30)], 315)
    f.photo(911, 166, 1649, 1274)
    f.text("Event name", "BRIDGE2AI × PARTNER EVENT NAME", 669, 77, 1772, 178, SERIF, NAVY, 60, "right")
    f.text("Talk title", "Talk Title Goes Here: Subtitle Goes Here If Needed", 160, 387, 1360, 598, SANS, NAVY, 95, "left", line=0.95)
    f.text("Speaker name", "Speaker Name, Credentials", 160, 1000, 1200, 120, SERIF, NAVY, 80)
    f.text("Affiliation", "Institution Name", 160, 1130, 1200, 60, SERIF, NAVY, 60)
    prs.save(os.path.join(OUT, "B2AI-ELSI-Blog-Cover-16x9.pptx"))


def elsi_banner():
    prs = new_prs(1200, 400, "Bridge2AI - ELSI Blog Cover Banner")
    f = Frame(prs, 1200, 400)
    f.background([(0, (220, 231, 250), 100), (50, (214, 218, 245), 100), (100, (176, 200, 240), 100)], 0)
    f.circle("Circle top-left", 130, -50, 165, [(0, (175, 200, 248), 70), (100, (225, 236, 252), 30)], 315)
    f.photo(583, 4, 654, 509)
    f.text("Talk title", "Talk Title Goes Here: Subtitle Goes Here If Needed", 101, 124, 645, 101, SANS, NAVY, 36)
    f.text("Speaker name and affiliation", ["Speaker Name, Credentials", "Institution Name"], 100, 255, 480, 78, SERIF, NAVY, 32)
    prs.save(os.path.join(OUT, "B2AI-ELSI-Blog-Cover-Banner.pptx"))


if __name__ == "__main__":
    os.makedirs(OUT, exist_ok=True)
    term_of_the_month(); elsi_16x9(); elsi_banner(); pr_banner()
    print("built", sorted(os.listdir(OUT)))
