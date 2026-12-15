"""One-slider « RSNA 2026 – Recap » : gabarit PowerPoint en verre dépoli (glassmorphism).

    python3 tools/rsna_one_slider.py [--out livrables/RSNA_2026_One_Slider_Template.pptx]
                                     [--font "Neue Frutiger World"]

Principe
- Le décor (fond lumineux, cartes de verre, cadres photo, bulles) est dessiné en HTML/CSS,
  rendu en image 4K par Chromium (Playwright) et posé en ARRIÈRE-PLAN de la slide :
  il ne peut pas être déplacé par erreur.
- Tout le texte est éditable (zones de texte natives), en blanc et gris uniquement.
- Les 3 photos sont de vrais espaces réservés « Image » (masque de la mise en page) :
  un clic sur l'icône insère la photo, recadrée automatiquement dans le cadre arrondi.
- Le 3e produit (la nouveauté) a une carte plus large et plus lumineuse.
- Les messages clés des 3 produits sont regroupés dans un bandeau commun sous les cartes.
- Aucune donnée produit dans ce script : uniquement des textes d'exemple.
"""
import argparse, subprocess, tempfile
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

ROOT = Path(__file__).resolve().parent.parent

# ------------------------------------------------------------------ couleurs du texte (pas de bleu)
WHITE = "FFFFFF"
SOFT = "E6E9EF"      # texte courant
MUTED = "AEB4C0"     # texte secondaire
FAINT = "858C99"     # mentions

# ------------------------------------------------------------------ grille (pouces)
SW, SH = 13.333, 7.5
PX = 144                      # px par pouce dans le rendu HTML (1920 x 1080)
MX = 0.55                     # marge latérale
GAP = 0.26                    # gouttière entre cartes
CY, CH = 1.50, 4.42           # haut et hauteur des cartes
W3 = 4.45                     # largeur de la carte « nouveauté »
W12 = (SW - 2 * MX - 2 * GAP - W3) / 2
WIDTHS = [W12, W12, W3]
PAD = 0.24
TAG_Y, TAG_H = 0.22, 0.30     # bulles « modalité » / « nouveauté »
PH_Y, PH_H = 0.66, 1.22       # cadre photo
NAME_Y, SUB_Y = 2.0, 2.34
BEN_Y, BEN_LH, BEN_N = 2.70, 0.218, 7
KB_LABEL_Y = 6.04             # libellé du bandeau des messages clés
KB_Y, KB_H = 6.28, 0.74       # bandeau des messages clés
FOOT_Y = 7.17


def card_x(i):
    return MX + sum(WIDTHS[:i]) + i * GAP


def px(v):
    return round(v * PX, 2)


# ------------------------------------------------------------------ décor HTML
def bubble(x, y, w, h, bright=False):
    cls = "bubble bright" if bright else "bubble"
    return f'<div class="{cls}" style="left:{px(x)}px;top:{px(y)}px;width:{px(w)}px;height:{px(h)}px"></div>'


def tag_w(text, size=9.5):
    return 0.24 + len(text) * size * 0.0072


def background_html(tags):
    parts = []
    for i in range(3):
        x, w = card_x(i), WIDTHS[i]
        hero = i == 2
        inner = [
            '<div class="sheen"></div>',
            bubble(PAD, TAG_Y, tag_w(tags[i]), TAG_H),
            f'<div class="photo{" hero" if hero else ""}" style="left:{px(PAD)}px;top:{px(PH_Y)}px;'
            f'width:{px(w - 2 * PAD)}px;height:{px(PH_H)}px"></div>',
            f'<div class="rule" style="left:{px(PAD)}px;top:{px(SUB_Y + 0.31)}px;width:{px(w - 2 * PAD)}px"></div>',
        ]
        if hero:
            nw = tag_w("Nouveauté")
            inner.append(bubble(w - PAD - nw, TAG_Y, nw, TAG_H, bright=True))
        parts.append(f'<div class="card{" hero" if hero else ""}" style="left:{px(x)}px;top:{px(CY)}px;'
                     f'width:{px(w)}px;height:{px(CH)}px">{"".join(inner)}</div>')
    # bandeau des messages clés : une seule bulle, 3 segments alignés sur les cartes
    segs = []
    for i in range(1, 3):
        x0 = card_x(i) - MX
        if i == 2:
            segs.append(f'<div class="kseg" style="left:{px(x0 - GAP / 2)}px;width:{px(WIDTHS[2] + GAP / 2 + 0.01)}px"></div>')
        segs.append(f'<div class="ksep" style="left:{px(x0 - GAP / 2)}px"></div>')
    band = (f'<div class="kband" style="left:{px(MX)}px;top:{px(KB_Y)}px;width:{px(SW - 2 * MX)}px;'
            f'height:{px(KB_H)}px">{"".join(segs)}</div>')
    return f"""<!doctype html><html><head><meta charset="utf-8"><style>
*{{margin:0;padding:0;box-sizing:border-box}}
html,body{{width:1920px;height:1080px;overflow:hidden;background:#020611}}
.stage{{position:absolute;inset:0;overflow:hidden;background:linear-gradient(180deg,#030a1f 0%,#01040d 100%)}}
.blob{{position:absolute;border-radius:50%}}
.card{{position:absolute;border-radius:28px;overflow:hidden;
  background:linear-gradient(155deg,rgba(255,255,255,.12) 0%,rgba(255,255,255,.045) 40%,rgba(255,255,255,.03) 100%);
  backdrop-filter:blur(40px) saturate(140%);-webkit-backdrop-filter:blur(40px) saturate(140%);
  border:1px solid rgba(255,255,255,.16);
  box-shadow:inset 0 1px 0 rgba(255,255,255,.28),0 30px 70px rgba(0,3,15,.55)}}
.card.hero{{
  background:linear-gradient(115deg,rgba(225,236,255,.30) 0%,rgba(110,160,255,.20) 30%,rgba(25,70,190,.16) 62%,rgba(6,18,60,.20) 100%);
  border:1.4px solid rgba(255,255,255,.55);
  box-shadow:inset 0 1.5px 0 rgba(255,255,255,.75),inset 0 0 30px rgba(170,205,255,.18),
             0 0 0 1px rgba(160,200,255,.18),0 0 60px rgba(90,150,255,.45),0 40px 90px rgba(0,3,15,.6)}}
.sheen{{position:absolute;inset:0;background:radial-gradient(120% 60% at 0% 0%,rgba(255,255,255,.10),rgba(255,255,255,0) 60%)}}
/* bulle en verre : clair à gauche, profond à droite, liseré lumineux (réf. « pills ») */
.bubble{{position:absolute;border-radius:999px;
  background:linear-gradient(90deg,rgba(235,242,255,.34) 0%,rgba(120,165,255,.22) 40%,rgba(20,50,150,.18) 75%,rgba(5,15,50,.10) 100%);
  border:1px solid rgba(255,255,255,.55);
  box-shadow:inset 0 1px 0 rgba(255,255,255,.65),inset 0 -1.5px 3px rgba(110,160,255,.35),0 0 10px rgba(140,185,255,.25)}}
.bubble.bright{{
  background:linear-gradient(90deg,rgba(245,248,255,.62) 0%,rgba(160,195,255,.42) 45%,rgba(50,100,220,.32) 100%);
  border:1px solid rgba(255,255,255,.85);
  box-shadow:inset 0 1px 0 #fff,inset 0 -2px 4px rgba(90,140,255,.45),0 0 16px rgba(150,195,255,.55)}}
.photo{{position:absolute;border-radius:18px;overflow:hidden;
  background:radial-gradient(85% 110% at 50% 115%,rgba(150,190,255,.28) 0%,rgba(40,90,210,.14) 50%,rgba(0,0,0,0) 80%),
             linear-gradient(180deg,rgba(255,255,255,.05),rgba(255,255,255,.02));
  border:1px solid rgba(255,255,255,.14);
  box-shadow:inset 0 1px 0 rgba(255,255,255,.22)}}
.photo.hero{{border-color:rgba(255,255,255,.30);
  background:radial-gradient(85% 110% at 50% 115%,rgba(190,215,255,.40) 0%,rgba(60,110,230,.18) 50%,rgba(0,0,0,0) 80%),
             linear-gradient(180deg,rgba(255,255,255,.08),rgba(255,255,255,.03))}}
.rule{{position:absolute;height:1px;background:linear-gradient(90deg,rgba(255,255,255,.35),rgba(255,255,255,0))}}
.kband{{position:absolute;border-radius:999px;overflow:hidden;
  background:linear-gradient(90deg,rgba(225,236,255,.20) 0%,rgba(100,150,255,.12) 30%,rgba(25,60,170,.12) 65%,rgba(8,20,60,.18) 100%);
  backdrop-filter:blur(30px);-webkit-backdrop-filter:blur(30px);
  border:1px solid rgba(255,255,255,.45);
  box-shadow:inset 0 1px 0 rgba(255,255,255,.6),inset 0 -2px 6px rgba(110,160,255,.25),0 0 30px rgba(90,150,255,.22)}}
.kseg{{position:absolute;top:0;bottom:0;
  background:linear-gradient(90deg,rgba(170,205,255,.0),rgba(170,205,255,.20) 18%,rgba(120,170,255,.16) 100%)}}
.ksep{{position:absolute;top:18%;bottom:18%;width:1px;
  background:linear-gradient(180deg,rgba(255,255,255,0),rgba(255,255,255,.45),rgba(255,255,255,0))}}
.foot{{position:absolute;left:{px(MX)}px;right:{px(MX)}px;top:{px(FOOT_Y - 0.06)}px;height:1px;
  background:linear-gradient(90deg,rgba(255,255,255,.14),rgba(255,255,255,.04))}}
.grain{{position:absolute;inset:0;opacity:.06;mix-blend-mode:overlay}}
</style></head><body><div class="stage">
  <div class="blob" style="left:-260px;top:300px;width:1100px;height:900px;background:#0B5ED7;opacity:.55;filter:blur(140px)"></div>
  <div class="blob" style="left:1150px;top:80px;width:1000px;height:900px;background:#1f6fff;opacity:.60;filter:blur(150px)"></div>
  <div class="blob" style="left:1380px;top:260px;width:520px;height:520px;background:#a9cbff;opacity:.40;filter:blur(120px)"></div>
  <div class="blob" style="left:560px;top:-320px;width:900px;height:520px;background:#0a3fa8;opacity:.45;filter:blur(140px)"></div>
  {''.join(parts)}
  {band}
  <div class="foot"></div>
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
  await p.screenshot({ path: out, type: 'jpeg', quality: 92 });
  await b.close();
})();
"""


def render_background(work: Path, tags) -> Path:
    (work / "bg.html").write_text(background_html(tags))
    (work / "render.js").write_text(RENDER_JS)
    out = work / "bg.jpg"
    subprocess.run(["node", str(work / "render.js"), str(work / "bg.html"), str(out)], check=True, cwd=work)
    return out


# ------------------------------------------------------------------ PowerPoint
def set_bg_picture(slide, img_path):
    _, rid = slide.part.get_or_add_image_part(str(img_path))
    cSld = slide._element.find(qn("p:cSld"))
    for old in cSld.findall(qn("p:bg")):
        cSld.remove(old)
    bg = etree.fromstring(
        '<p:bg xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="{rid}"/><a:srcRect/>'
        '<a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>')
    cSld.insert(0, bg)


def add_pic_placeholders(layout, font):
    """Ajoute 3 espaces réservés « Image » arrondis à la mise en page."""
    tree = layout.shapes._spTree
    for i in range(3):
        x, y = card_x(i) + PAD, CY + PH_Y
        w, h = WIDTHS[i] - 2 * PAD, PH_H
        sp = etree.fromstring(f"""
<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
      xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
 <p:nvSpPr><p:cNvPr id="{100 + i}" name="Photo produit {i + 1}"/>
  <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="pic" sz="quarter" idx="{20 + i}"/></p:nvPr></p:nvSpPr>
 <p:spPr><a:xfrm><a:off x="{Inches(x)}" y="{Inches(y)}"/><a:ext cx="{Inches(w)}" cy="{Inches(h)}"/></a:xfrm>
  <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 10000"/></a:avLst></a:prstGeom>
  <a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>
 <p:txBody><a:bodyPr lIns="91440" rIns="91440" anchor="ctr"><a:normAutofit/></a:bodyPr>
  <a:lstStyle><a:lvl1pPr marL="0" indent="0" algn="ctr"><a:buNone/>
   <a:defRPr sz="1000"><a:solidFill><a:srgbClr val="{MUTED}"/></a:solidFill>
   <a:latin typeface="{font}"/></a:defRPr></a:lvl1pPr></a:lstStyle>
  <a:p><a:r><a:rPr lang="fr-FR"/><a:t>Photo produit {i + 1} (PNG détouré idéal)</a:t></a:r></a:p></p:txBody>
</p:sp>""")
        tree.append(sp)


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
            for c in list(bp):
                bp.remove(c)
            etree.SubElement(bp, qn("a:normAutofit"))
        return tf

    def run(self, p, text, size, color=WHITE, bold=False):
        r = p.add_run()
        r.text = text
        f = r.font
        f.size, f.bold, f.name = Pt(size), bold, self.font
        f.color.rgb = RGBColor.from_string(color)
        return r

    def line(self, x, y, w, h, text, size, color=WHITE, bold=False, align=PP_ALIGN.LEFT,
             anchor=MSO_ANCHOR.TOP, name="Texte"):
        tf = self.box(x, y, w, h, name, anchor)
        p = tf.paragraphs[0]
        p.alignment = align
        self.run(p, text, size, color, bold)
        return tf


def bullets(tf, items, size, font, lh_pt, color):
    for k, txt in enumerate(items):
        p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        pPr = p._p.get_or_add_pPr()
        pPr.set("marL", str(Emu(Inches(0.16))))
        pPr.set("indent", str(-Emu(Inches(0.16))))
        ln = etree.SubElement(pPr, qn("a:lnSpc"))
        etree.SubElement(ln, qn("a:spcPts")).set("val", str(int(lh_pt * 100)))
        clr = etree.SubElement(pPr, qn("a:buClr"))
        etree.SubElement(clr, qn("a:srgbClr")).set("val", MUTED)
        etree.SubElement(pPr, qn("a:buSzPct")).set("val", "100000")
        etree.SubElement(pPr, qn("a:buFont")).set("typeface", "Arial")
        etree.SubElement(pPr, qn("a:buChar")).set("char", "•")
        r = p.add_run()
        r.text = txt
        r.font.size, r.font.name = Pt(size), font
        r.font.color.rgb = RGBColor.from_string(color)


def build(out: Path, font: str):
    tags = ["Modalité", "Modalité", "Modalité"]
    with tempfile.TemporaryDirectory() as d:
        bg = render_background(Path(d), tags)

        prs = Presentation()
        prs.slide_width, prs.slide_height = Inches(SW), Inches(SH)
        layout = prs.slide_layouts[6]  # « Vide »
        layout.name = "RSNA One-slider – 3 produits"
        add_pic_placeholders(layout, font)
        slide = prs.slides.add_slide(layout)
        set_bg_picture(slide, bg)
        for ph in slide.placeholders:
            ph.name = f"Photo produit {ph.placeholder_format.idx - 19}"
        T = Text(slide, font)

        # ---------------- en-tête
        T.line(MX, 0.42, 4, 0.28, "✱  RSNA 2026 · Recap", 12, WHITE, name="Surtitre")
        T.line(MX, 0.74, 8.2, 0.62, "Les nouveautés Philips à retenir", 32, WHITE, name="Titre")
        T.line(SW - MX - 4.4, 0.86, 4.4, 0.5,
               "Trois solutions présentées à Chicago, dont une nouveauté.", 11, MUTED,
               align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.BOTTOM, name="Introduction")

        # ---------------- 3 cartes produit
        for i in range(3):
            x0, w = card_x(i), WIDTHS[i]
            xi, wi = x0 + PAD, w - 2 * PAD
            n, hero = i + 1, i == 2
            T.line(xi, CY + TAG_Y, tag_w(tags[i]), TAG_H, tags[i], 9.5, WHITE,
                   align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, name=f"P{n} – Modalité")
            if hero:
                nw = tag_w("Nouveauté")
                T.line(x0 + w - PAD - nw, CY + TAG_Y, nw, TAG_H, "Nouveauté", 9.5, WHITE, True,
                       PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, name="P3 – Badge nouveauté")
            T.line(xi, CY + NAME_Y, wi, 0.36, f"Nom du produit {n}", 20 if hero else 18, WHITE, True,
                   name=f"P{n} – Nom")
            T.line(xi, CY + SUB_Y, wi, 0.26, "Le bénéfice principal, en une ligne", 10.5, MUTED,
                   name=f"P{n} – Accroche")
            tf = T.box(xi, CY + BEN_Y, wi, BEN_LH * BEN_N + 0.04, f"P{n} – Avantages", autofit=True)
            bullets(tf, [f"Avantage {k + 1}, formulé simplement" for k in range(BEN_N)],
                    10, font, BEN_LH * 72, WHITE if hero else SOFT)

        # ---------------- messages clés regroupés
        T.line(MX + 0.05, KB_LABEL_Y, 4, 0.24, "Messages clés", 11, MUTED, name="Messages clés – titre")
        for i in range(3):
            x0, w = card_x(i), WIDTHS[i]
            pad_l = 0.40 if i == 0 else 0.20
            tf = T.box(x0 + pad_l, KB_Y, w - pad_l - 0.2, KB_H, f"P{i + 1} – Message clé", MSO_ANCHOR.MIDDLE)
            T.run(tf.paragraphs[0], f"Nom du produit {i + 1}", 9, MUTED if i < 2 else SOFT)
            T.run(tf.add_paragraph(), "La phrase à retenir sur ce produit", 12, WHITE, i == 2)

        # ---------------- pied de page
        T.line(MX, FOOT_Y + 0.03, 7, 0.2, "Philips internal use only · © 2026 Koninklijke Philips N.V.",
               8, FAINT, name="Mention")
        T.line(SW - MX - 4, FOOT_Y, 4, 0.24, "PHILIPS", 12, WHITE, True, PP_ALIGN.RIGHT,
               name="Logo (remplacer par le logo officiel)")

        slide.notes_slide.notes_text_frame.text = (
            "Gabarit : remplacez les textes d'exemple. Photos : cliquez sur l'icône de chaque cadre "
            "(PNG détouré recommandé). Le décor est l'arrière-plan de la slide (Format de l'arrière-plan). "
            "Remplacez le mot PHILIPS du pied de page par le logo officiel.")
        out.parent.mkdir(parents=True, exist_ok=True)
        prs.save(out)
    return out


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=str(ROOT / "livrables/RSNA_2026_One_Slider_Template.pptx"))
    ap.add_argument("--font", default="Neue Frutiger World")
    a = ap.parse_args()
    print(build(Path(a.out), a.font))
