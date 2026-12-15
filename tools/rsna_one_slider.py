"""One-slider « RSNA 2026 – Recap », direction « studio clair » (v3).

    python3 tools/rsna_one_slider.py [--photos livrables/photos] [--font "Neue Frutiger World"]
                                     [--out livrables/RSNA_2026_One_Slider_Template.pptx]

Parti pris
- Fond clair, asymétrique : la nouveauté (produit 3) occupe la moitié droite, en grand ;
  les produits 1 et 2 sont empilés à gauche, en lignes éditoriales (photo + texte).
- Les produits font le décor. Une seule forme bleue floutée (bleu Philips) derrière la nouveauté.
- Verre dépoli réel : le panneau de la nouveauté est posé sur une copie floutée de ce qu'il
  recouvre (fond + machine), puis un voile blanc translucide natif PowerPoint.
- Texte noir et gris uniquement ; le bleu n'apparaît qu'en ponctuation (petits traits).
- Messages clés des 3 produits regroupés dans une bande éditoriale en bas.
- Tout le texte et les photos sont des objets PowerPoint modifiables ; seul le fond
  (forme floue + ombres portées) est une image d'arrière-plan.

Photos attendues dans --photos : produit1.png, produit2.png, produit3.png (PNG détourés).
"""
import argparse, json, subprocess, tempfile
from pathlib import Path

from lxml import etree
from PIL import Image, ImageDraw, ImageFilter
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

ROOT = Path(__file__).resolve().parent.parent

INK = "FFFFFF"      # titres
BODY = "F2F3F5"     # texte courant
GREY = "D3D6DB"     # secondaire
LIGHT = "B4B9C1"    # mentions
BLUE = "0B5ED7"     # bleu Philips : ponctuation graphique seulement

SW, SH = 13.333, 7.5
PX = 144                       # px/pouce du rendu HTML (1920 x 1080), x2 à l'export
MX = 0.6

# colonne gauche : produits 1 et 2
ROWS = [1.98, 4.12]            # haut de chaque ligne
ROW_H = 1.98
PH_X, PH_W = 0.5, 2.25         # zone photo
TX_X, TX_W = 2.98, 3.32        # zone texte
LEFT_END = TX_X + TX_W

# nouveauté
HERO_BOX = (7.05, 0.62, 5.85, 4.25)    # zone max de la machine (x, y, w, h)
PANEL = (6.78, 3.42, 3.78, 2.56)       # panneau de verre (x, y, w, h)

KEY_BAND = (0.6, 6.22, 12.133, 0.74)   # bande de verre des messages clés (x, y, w, h)
FOOT_Y = 7.06

# Textes réels (confidentiels) : livrables/rsna_contenu.json, jamais versionné.
DEFAULT_CONTENT = {
    "key_messages": [["Produit 1", "Le message à retenir"], ["Produit 2", "Le message à retenir"],
                     ["Produit 3", "Le message à retenir"]],
    "source": "Source : [document, date, pages].",
}


def px(v):
    return round(v * PX, 2)


# ------------------------------------------------------------------ photos
def load_product(path: Path, scale=2):
    im = Image.open(path).convert("RGBA")
    im = im.crop(im.getbbox())
    im = im.resize((im.width * scale, im.height * scale), Image.LANCZOS)
    return im.filter(ImageFilter.UnsharpMask(radius=2, percent=60, threshold=2))


def fit(im, box, valign="bottom"):
    x, y, w, h = box
    r = min(w / im.width, h / im.height)
    fw, fh = im.width * r, im.height * r
    fx = x + (w - fw) / 2
    fy = y + (h - fh) if valign == "bottom" else y + (h - fh) / 2
    return fx, fy, fw, fh


# ------------------------------------------------------------------ fond
def background_html(shadows):
    sh = "".join(
        f'<div class="shadow" style="left:{px(cx - w / 2)}px;top:{px(cy - h / 2)}px;width:{px(w)}px;height:{px(h)}px;opacity:{o}"></div>'
        for cx, cy, w, h, o in shadows)
    return f"""<!doctype html><html><head><meta charset="utf-8"><style>
*{{margin:0;padding:0;box-sizing:border-box}}
html,body{{width:1920px;height:1080px;overflow:hidden}}
.stage{{position:absolute;inset:0;overflow:hidden;
  background:radial-gradient(140% 120% at 0% 0%,#001a85 0%,#00126E 45%,#000d55 100%)}}
.b{{position:absolute;border-radius:50%}}
.shadow{{position:absolute;border-radius:50%;background:radial-gradient(closest-side,rgba(0,4,30,.8),rgba(0,4,30,0));filter:blur(7px)}}
.grain{{position:absolute;inset:0;opacity:.07;mix-blend-mode:overlay}}
</style></head><body><div class="stage">
  <!-- forme bleue floutée derrière la nouveauté (réf. « Glassmorphism ») -->
  <!-- éclairage studio derrière la nouveauté : la machine sombre se détache sur une lumière claire -->
  <div class="b" style="left:1000px;top:-120px;width:1000px;height:920px;background:#0B3FC4;filter:blur(140px);opacity:.9"></div>
  <div class="b" style="left:1220px;top:40px;width:660px;height:620px;background:#4f86ff;filter:blur(120px);opacity:.8"></div>
  <div class="b" style="left:1390px;top:150px;width:380px;height:400px;background:#d6e4ff;filter:blur(95px);opacity:.75"></div>
  <!-- profondeur : bas plus sombre -->
  <div class="b" style="left:-300px;top:720px;width:1500px;height:700px;background:#000a45;filter:blur(140px);opacity:.8"></div>
  {sh}
  <svg class="grain" width="1920" height="1080"><filter id="n"><feTurbulence type="fractalNoise" baseFrequency=".9" numOctaves="2" stitchTiles="stitch"/></filter>
    <rect width="100%" height="100%" filter="url(#n)"/></svg>
</div></body></html>"""


RENDER_JS = """
const { chromium } = require('playwright');
(async () => {
  const [html, out] = process.argv.slice(2);
  const b = await chromium.launch();
  const p = await b.newPage({ viewport: { width: 1920, height: 1080 }, deviceScaleFactor: 2 });
  await p.goto('file://' + html);
  await p.waitForTimeout(300);
  await p.screenshot({ path: out, type: 'png' });
  await b.close();
})();
"""


def render_background(work, shadows):
    (work / "bg.html").write_text(background_html(shadows))
    (work / "render.js").write_text(RENDER_JS)
    out = work / "bg.png"
    subprocess.run(["node", str(work / "render.js"), str(work / "bg.html"), str(out)], check=True, cwd=work)
    return out


def frosted_crop(bg_png, hero_im, hero_rect, panel, out):
    """Copie floutée de ce que recouvre le panneau (fond + machine)."""
    k = 2 * PX  # px/pouce de l'image de fond
    canvas = Image.open(bg_png).convert("RGBA")
    x, y, w, h = hero_rect
    canvas.alpha_composite(hero_im.resize((round(w * k), round(h * k)), Image.LANCZOS), (round(x * k), round(y * k)))
    px_, py_, pw, ph = panel
    m = 60
    crop = canvas.crop((round(px_ * k) - m, round(py_ * k) - m, round((px_ + pw) * k) + m, round((py_ + ph) * k) + m))
    crop = crop.filter(ImageFilter.GaussianBlur(26)).crop((m, m, crop.width - m, crop.height - m))
    mask = Image.new("L", crop.size, 0)
    ImageDraw.Draw(mask).rounded_rectangle((0, 0, crop.width - 1, crop.height - 1), radius=round(0.2 * k), fill=255)
    crop.putalpha(mask)
    crop.convert("RGBA").save(out)
    return out


def bg_to_jpeg(bg_png, out):
    Image.open(bg_png).convert("RGB").save(out, quality=92)
    return out


# ------------------------------------------------------------------ PowerPoint
def set_bg_picture(slide, img_path):
    _, rid = slide.part.get_or_add_image_part(str(img_path))
    cSld = slide._element.find(qn("p:cSld"))
    bg = etree.fromstring(
        '<p:bg xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="{rid}"/><a:srcRect/>'
        '<a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>')
    cSld.insert(0, bg)


def alpha_fill(shape, hex_, alpha):
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(hex_)
    clr = shape.fill._xPr.find(qn("a:solidFill"))[0]
    etree.SubElement(clr, qn("a:alpha")).set("val", str(int(alpha * 100000)))


def glass_panel(slide, rect, blur_png):
    x, y, w, h = rect
    pic = slide.shapes.add_picture(str(blur_png), Inches(x), Inches(y), Inches(w), Inches(h))
    pic.name = "Verre – flou (à régénérer si la machine bouge)"
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    s.name = "Verre – voile"
    s.adjustments[0] = 0.2 / min(w, h)
    alpha_fill(s, "FFFFFF", 0.18)
    s.line.width = Pt(1)
    s.line.fill.solid()
    s.line.fill.fore_color.rgb = RGBColor(255, 255, 255)
    etree.SubElement(s.line._get_or_add_ln().find(qn("a:solidFill"))[0], qn("a:alpha")).set("val", "60000")
    spPr = s._element.spPr
    eff = etree.SubElement(spPr, qn("a:effectLst"))
    sh = etree.SubElement(eff, qn("a:outerShdw"), blurRad=str(Emu(Inches(0.35))), dist=str(Emu(Inches(0.08))),
                          dir="5400000", algn="t", rotWithShape="0")
    c = etree.SubElement(sh, qn("a:srgbClr"), val="001A55")
    etree.SubElement(c, qn("a:alpha")).set("val", "30000")
    s.text_frame.text = ""
    return s


def bar(slide, x, y, w=0.32, h=0.035, name="Trait bleu"):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    s.name = name
    s.fill.solid()
    s.fill.fore_color.rgb = RGBColor.from_string("FFFFFF")
    s.line.fill.background()
    s.shadow.inherit = False
    return s


def hairline(slide, x, y, w, color="FFFFFF", name="Filet", alpha=0.28):
    from pptx.enum.shapes import MSO_CONNECTOR
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x), Inches(y), Inches(x + w), Inches(y))
    c.name = name
    c.line.width = Pt(0.75)
    c.line.color.rgb = RGBColor.from_string(color)
    etree.SubElement(c.line._get_or_add_ln().find(qn("a:solidFill"))[0], qn("a:alpha")).set("val", str(int(alpha * 100000)))
    etree.SubElement(c._element.spPr, qn("a:effectLst"))
    st = c._element.find(qn("p:style"))
    if st is not None:
        c._element.remove(st)
    return c


def vline(slide, x, y, h, name="Séparateur", alpha=0.3):
    from pptx.enum.shapes import MSO_CONNECTOR
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x), Inches(y), Inches(x), Inches(y + h))
    c.name = name
    c.line.width = Pt(0.75)
    c.line.color.rgb = RGBColor(255, 255, 255)
    etree.SubElement(c.line._get_or_add_ln().find(qn("a:solidFill"))[0], qn("a:alpha")).set("val", str(int(alpha * 100000)))
    etree.SubElement(c._element.spPr, qn("a:effectLst"))
    st = c._element.find(qn("p:style"))
    if st is not None:
        c._element.remove(st)
    return c


class Text:
    def __init__(self, slide, font):
        self.s, self.font = slide, font

    def box(self, x, y, w, h, name, anchor=MSO_ANCHOR.TOP, autofit=False):
        tb = self.s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tb.name = name
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = anchor
        if autofit:
            bp = tf._txBody.find(qn("a:bodyPr"))
            for tag in ("a:spAutoFit", "a:noAutofit", "a:normAutofit"):  # un seul ajustement autorisé
                for el in bp.findall(qn(tag)):
                    bp.remove(el)
            etree.SubElement(bp, qn("a:normAutofit"))
        return tf

    def run(self, p, text, size, color=BODY, bold=False):
        r = p.add_run()
        r.text = text
        r.font.size, r.font.bold, r.font.name = Pt(size), bold, self.font
        r.font.color.rgb = RGBColor.from_string(color)
        return r

    def line(self, x, y, w, h, text, size, color=BODY, bold=False, align=PP_ALIGN.LEFT,
             anchor=MSO_ANCHOR.TOP, name="Texte"):
        tf = self.box(x, y, w, h, name, anchor)
        tf.paragraphs[0].alignment = align
        self.run(tf.paragraphs[0], text, size, color, bold)
        return tf

    def benefits(self, x, y, w, n, size, lh_pt, name):
        tf = self.box(x, y, w, n * lh_pt / 72 + 0.05, name, autofit=True)
        for k in range(n):
            p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
            pPr = p._p.get_or_add_pPr()
            pPr.set("marL", str(Emu(Inches(0.14))))
            pPr.set("indent", str(-Emu(Inches(0.14))))
            ln = etree.SubElement(pPr, qn("a:lnSpc"))
            etree.SubElement(ln, qn("a:spcPts")).set("val", str(int(lh_pt * 100)))
            clr = etree.SubElement(pPr, qn("a:buClr"))
            etree.SubElement(clr, qn("a:srgbClr")).set("val", LIGHT)
            etree.SubElement(pPr, qn("a:buFont")).set("typeface", "Arial")
            etree.SubElement(pPr, qn("a:buChar")).set("char", "–")
            self.run(p, f"Avantage {k + 1}, formulé simplement", size, BODY)
        return tf


def build(photos: Path, out: Path, font: str, content: dict):
    KEY_MESSAGES, SOURCE = content["key_messages"], content["source"]
    ims = [load_product(photos / f"produit{i}.png") for i in (1, 2, 3)]
    # emplacements des photos
    rects = [fit(ims[i], (PH_X, ROWS[i] + 0.12, PH_W, ROW_H - 0.3)) for i in range(2)]
    rects.append(fit(ims[2], HERO_BOX))
    shadows = [(x + w * 0.52, y + h - 0.03, w * 0.95, 0.22, .55) for x, y, w, h in rects[:2]]
    hx, hy, hw, hh = rects[2]
    shadows.append((hx + hw * 0.55, hy + hh - 0.05, hw * 0.95, 0.38, .6))

    with tempfile.TemporaryDirectory() as d:
        work = Path(d)
        bg_png = render_background(work, shadows)
        bg_jpg = bg_to_jpeg(bg_png, work / "bg.jpg")
        blur = frosted_crop(bg_png, ims[2], rects[2], PANEL, work / "frost.png")
        key_blur = frosted_crop(bg_png, ims[2], rects[2], KEY_BAND, work / "frost_key.png")
        files = []
        for i, im in enumerate(ims):
            f = work / f"p{i + 1}.png"
            im.save(f)
            files.append(f)

        prs = Presentation()
        prs.slide_width, prs.slide_height = Inches(SW), Inches(SH)
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        set_bg_picture(slide, bg_jpg)
        T = Text(slide, font)

        # ---------------- en-tête
        T.line(MX, 0.5, 4, 0.25, "RSNA 2026 · Recap", 11, GREY, name="Surtitre")
        T.line(MX, 0.76, 6.6, 0.6, "Les nouveautés Philips à retenir", 32, INK, name="Titre")
        T.line(MX, 1.36, 5.6, 0.3, "Trois solutions présentées à Chicago, dont une nouveauté.", 11, GREY,
               name="Introduction")

        # ---------------- produits 1 et 2 (lignes éditoriales)
        hairline(slide, MX, ROWS[0] - 0.08, LEFT_END - MX, name="Filet haut")
        hairline(slide, MX, ROWS[1] - 0.08, LEFT_END - MX, name="Filet milieu")
        for i in range(2):
            y = ROWS[i]
            x, py, w, h = rects[i]
            pic = slide.shapes.add_picture(str(files[i]), Inches(x), Inches(py), Inches(w), Inches(h))
            pic.name = f"Photo produit {i + 1}"
            T.line(TX_X, y + 0.08, TX_W, 0.2, f"0{i + 1} · Modalité", 9, LIGHT, name=f"P{i + 1} – Modalité")
            T.line(TX_X, y + 0.28, TX_W, 0.34, f"Nom du produit {i + 1}", 18, INK, True, name=f"P{i + 1} – Nom")
            T.line(TX_X, y + 0.6, TX_W, 0.22, "Le bénéfice principal, en une ligne", 10, GREY,
                   name=f"P{i + 1} – Accroche")
            T.benefits(TX_X, y + 0.86, TX_W, 7, 9, 11.6, f"P{i + 1} – Avantages")

        # ---------------- nouveauté
        pic = slide.shapes.add_picture(str(files[2]), Inches(hx), Inches(hy), Inches(hw), Inches(hh))
        pic.name = "Photo produit 3 (nouveauté)"
        px_, py_, pw, ph = PANEL
        glass_panel(slide, PANEL, blur)
        ix, iw = px_ + 0.28, pw - 0.56
        bar(slide, ix, py_ + 0.3, name="P3 – Trait nouveauté")
        T.line(ix + 0.42, py_ + 0.22, iw - 0.42, 0.2, "Nouveauté · Modalité", 9, GREY, name="P3 – Modalité")
        T.line(ix, py_ + 0.46, iw, 0.4, "Nom du produit 3", 22, INK, True, name="P3 – Nom")
        T.line(ix, py_ + 0.84, iw, 0.22, "Le bénéfice principal, en une ligne", 10.5, BODY, name="P3 – Accroche")
        T.benefits(ix, py_ + 1.12, iw, 7, 9.5, 12.2, "P3 – Avantages")

        # ---------------- messages clés regroupés : une bande de verre, 3 segments
        bx, by, bw, bh = KEY_BAND
        glass_panel(slide, KEY_BAND, key_blur)
        T.line(bx + 0.3, by, 1.5, bh, "Messages clés", 10, GREY, anchor=MSO_ANCHOR.MIDDLE,
               name="Messages clés – titre")
        c0 = bx + 1.78
        cw = (bx + bw - 0.08 - c0) / 3
        # segment de la nouveauté légèrement éclairé
        hl = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(c0 + 2 * cw), Inches(by + 0.07),
                                    Inches(cw), Inches(bh - 0.14))
        hl.name = "P3 – Segment éclairé"
        hl.adjustments[0] = 0.5
        alpha_fill(hl, "FFFFFF", 0.13)
        hl.line.fill.background()
        etree.SubElement(hl._element.spPr, qn("a:effectLst"))
        for i in range(3):
            cx = c0 + i * cw
            if 0 < i < 3:
                vline(slide, cx, by + 0.18, bh - 0.36, name=f"Séparateur {i}")
            tx = cx + 0.28
            tf = T.box(tx, by, cw - 0.4, bh, f"P{i + 1} – Message clé", MSO_ANCHOR.MIDDLE)
            T.run(tf.paragraphs[0], KEY_MESSAGES[i][0], 8.5, LIGHT if i < 2 else GREY)
            p = tf.add_paragraph()
            T.run(p, KEY_MESSAGES[i][1], 14, INK, i == 2)

        # ---------------- pied de page
        tf = T.box(MX, FOOT_Y, 9.2, 0.3, "Source et mention")
        T.run(tf.paragraphs[0], SOURCE, 7, LIGHT)
        T.run(tf.add_paragraph(), "Philips internal use only · © 2026 Koninklijke Philips N.V.", 7, LIGHT)
        T.line(SW - MX - 3, FOOT_Y + 0.02, 3, 0.24, "PHILIPS", 12, INK, True, PP_ALIGN.RIGHT,
               name="Logo (remplacer par le logo officiel)")

        slide.notes_slide.notes_text_frame.text = (
            "Gabarit : remplacez les textes d'exemple. Photos : clic droit > Changer l'image (PNG détouré). "
            "Le panneau de verre de la nouveauté contient une copie floutée de la machine : si vous la déplacez, "
            "relancez tools/rsna_one_slider.py. Remplacez PHILIPS par le logo officiel.")
        out.parent.mkdir(parents=True, exist_ok=True)
        prs.save(out)
    return out


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--photos", default=str(ROOT / "livrables/photos"))
    ap.add_argument("--out", default=str(ROOT / "livrables/RSNA_2026_One_Slider_Template.pptx"))
    ap.add_argument("--font", default="Neue Frutiger World")
    ap.add_argument("--content", default=str(ROOT / "livrables/rsna_contenu.json"))
    a = ap.parse_args()
    c = Path(a.content)
    content = {**DEFAULT_CONTENT, **(json.loads(c.read_text()) if c.exists() else {})}
    print(build(Path(a.photos), Path(a.out), a.font, content))
