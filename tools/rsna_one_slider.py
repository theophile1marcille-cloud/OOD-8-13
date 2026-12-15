"""One-slider « RSNA 2026 – Recap » : gabarit PowerPoint en verre dépoli (glassmorphism).

    python3 tools/rsna_one_slider.py [--out livrables/RSNA_2026_One_Slider_Template.pptx]
                                     [--font "Segoe UI"] [--preview]

Principe
- Le décor (fond lumineux, cartes de verre, cadres photo, pastilles) est dessiné en HTML/CSS,
  rendu en image 4K par Chromium (Playwright) et posé en ARRIÈRE-PLAN de la slide :
  il ne peut pas être déplacé par erreur.
- Tout le texte est éditable (zones de texte natives PowerPoint).
- Les 3 photos sont de vrais espaces réservés « Image » (masque de la mise en page) :
  un clic sur l'icône insère la photo, recadrée automatiquement dans le cadre arrondi.
- Aucune donnée produit dans ce script : uniquement des textes d'exemple.
"""
import argparse, json, subprocess, tempfile
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

ROOT = Path(__file__).resolve().parent.parent

# ------------------------------------------------------------------ palette Philips
BLUE = "0B5ED7"      # bleu Philips
CYAN = "7FD1FF"      # accent lumineux
ICE = "CFE9FF"       # texte secondaire clair
NAVY = "020A24"      # bleu nuit (fond)
INK = "04153F"       # texte sur pastille claire
WHITE = "FFFFFF"

# ------------------------------------------------------------------ grille (pouces)
SW, SH = 13.333, 7.5
PX = 144                      # px par pouce dans le rendu HTML (1920 x 1080)
MX = 0.55                     # marge latérale
GAP = 0.28                    # gouttière entre cartes
CY, CH = 1.62, 5.46           # haut et hauteur des cartes
CW = (SW - 2 * MX - 2 * GAP) / 3
PAD = 0.26
# positions relatives à la carte
R_TOP = 0.24                  # ligne numéro + catégorie
PH_Y, PH_H = 0.62, 1.50       # cadre photo
NAME_Y, TAG_Y = 2.22, 2.60
DIV_Y = 2.96
BEN_Y, BEN_LH, BEN_N = 3.03, 0.236, 7
KEY_Y, KEY_H = 4.74, 0.52
CAT_W, CAT_H = 1.34, 0.28


def card_x(i):
    return MX + i * (CW + GAP)


def px(v):
    return round(v * PX, 2)


# ------------------------------------------------------------------ décor HTML
def background_html():
    cards = []
    for i in range(3):
        x = card_x(i)
        cards.append(f"""
<div class="card" style="left:{px(x)}px;top:{px(CY)}px;width:{px(CW)}px;height:{px(CH)}px">
  <div class="reeds"></div>
  <div class="sheen"></div>
  <div class="pill outline" style="right:{px(PAD)}px;top:{px(R_TOP - 0.02)}px;width:{px(CAT_W)}px;height:{px(CAT_H)}px"></div>
  <div class="photo" style="left:{px(PAD)}px;top:{px(PH_Y)}px;width:{px(CW - 2 * PAD)}px;height:{px(PH_H)}px">
    <div class="photo-glow"></div></div>
  <div class="divider" style="left:{px(PAD)}px;top:{px(DIV_Y)}px;width:{px(CW - 2 * PAD)}px"></div>
  <div class="key" style="left:{px(PAD)}px;top:{px(KEY_Y)}px;width:{px(CW - 2 * PAD)}px;height:{px(KEY_H)}px"></div>
</div>""")
    # pile de 3 pastilles lumineuses (une par produit), clin d'œil à la référence « pills »
    stack = []
    for k, (c1, c2, a) in enumerate([("#0a2f86", "#0B5ED7", .9), ("#1a6fe0", "#4aa6ff", .95), ("#8fd0ff", "#e3f4ff", 1)]):
        stack.append(f'<div class="spill" style="top:{k * 26}px;background:linear-gradient(180deg,{c2},{c1});opacity:{a};z-index:{k}"></div>')
    return f"""<!doctype html><html><head><meta charset="utf-8"><style>
*{{margin:0;padding:0;box-sizing:border-box}}
html,body{{width:1920px;height:1080px;overflow:hidden;background:#{NAVY}}}
.stage{{position:absolute;inset:0;overflow:hidden;
  background:radial-gradient(120% 90% at 85% 0%,#0a2a7a 0%,rgba(10,42,122,0) 55%),
             radial-gradient(90% 80% at 0% 100%,#06205e 0%,rgba(6,32,94,0) 60%),
             linear-gradient(180deg,#020a24 0%,#010616 100%)}}
.blob{{position:absolute;border-radius:50%;filter:blur(90px)}}
.ribbon{{position:absolute;left:-200px;top:330px;width:2400px;height:600px;filter:blur(38px);opacity:.95}}
.card{{position:absolute;border-radius:26px;overflow:hidden;
  background:linear-gradient(160deg,rgba(255,255,255,.13) 0%,rgba(255,255,255,.04) 45%,rgba(255,255,255,.07) 100%);
  backdrop-filter:blur(34px) saturate(150%);-webkit-backdrop-filter:blur(34px) saturate(150%);
  border:1.5px solid rgba(255,255,255,.17);
  box-shadow:inset 0 1.5px 0 rgba(255,255,255,.35),inset 0 -1px 0 rgba(255,255,255,.06),
             0 40px 80px rgba(0,4,20,.55),0 0 0 1px rgba(0,0,0,.15)}}
.reeds{{position:absolute;inset:0;opacity:.55;
  background:repeating-linear-gradient(90deg,rgba(255,255,255,.045) 0 2px,rgba(255,255,255,0) 2px 26px,rgba(0,0,30,.10) 26px 30px,rgba(255,255,255,0) 30px 44px);
  -webkit-mask-image:linear-gradient(180deg,#000 0%,rgba(0,0,0,.35) 45%,rgba(0,0,0,.15) 100%)}}
.sheen{{position:absolute;inset:0;background:linear-gradient(115deg,rgba(255,255,255,.10) 0%,rgba(255,255,255,0) 28%)}}
.pill{{position:absolute;border-radius:999px}}
.outline{{border:1.4px solid rgba(255,255,255,.55);background:rgba(255,255,255,.04)}}
.photo{{position:absolute;border-radius:18px;overflow:hidden;
  background:radial-gradient(90% 120% at 50% 120%,rgba(127,209,255,.55) 0%,rgba(11,94,215,.25) 45%,rgba(11,94,215,0) 75%),
             linear-gradient(180deg,rgba(4,20,70,.55),rgba(8,40,120,.45));
  border:1.4px solid rgba(255,255,255,.16);
  box-shadow:inset 1.5px 1.5px 0 rgba(255,255,255,.45),inset 0 0 40px rgba(127,209,255,.18),0 0 30px rgba(11,94,215,.25)}}
.photo-glow{{position:absolute;left:-10%;top:-60%;width:70%;height:120%;border-radius:50%;
  background:radial-gradient(closest-side,rgba(255,255,255,.12),rgba(255,255,255,0))}}
.divider{{position:absolute;height:1.4px;
  background:linear-gradient(90deg,rgba(127,209,255,.9),rgba(127,209,255,.25) 55%,rgba(255,255,255,0))}}
.key{{position:absolute;border-radius:999px;
  background:linear-gradient(180deg,#f2f9ff 0%,#bfe3ff 45%,#7cc2ff 100%);
  box-shadow:0 0 28px rgba(127,209,255,.55),0 10px 24px rgba(0,10,40,.45),
             inset 0 2px 0 rgba(255,255,255,.95),inset 0 -8px 14px rgba(11,94,215,.30)}}
.eyebrow{{position:absolute;left:{px(MX)}px;top:{px(0.42)}px;width:{px(2.35)}px;height:{px(0.34)}px;
  border-radius:999px;border:1.4px solid rgba(255,255,255,.6);background:rgba(255,255,255,.05);
  backdrop-filter:blur(10px)}}
.stack{{position:absolute;right:{px(MX)}px;top:{px(0.40)}px;width:{px(1.65)}px;height:{px(1.0)}px}}
.spill{{position:absolute;left:0;width:100%;height:{px(0.5)}px;border-radius:999px;
  border:1px solid rgba(255,255,255,.35);
  box-shadow:inset 0 2px 0 rgba(255,255,255,.55),0 0 26px rgba(80,170,255,.45),0 -6px 18px rgba(0,0,0,.35)}}
.footline{{position:absolute;left:{px(MX)}px;right:{px(MX)}px;top:{px(7.16)}px;height:1px;
  background:linear-gradient(90deg,rgba(255,255,255,0),rgba(255,255,255,.18) 20%,rgba(255,255,255,.18) 80%,rgba(255,255,255,0))}}
.grain{{position:absolute;inset:0;opacity:.07;mix-blend-mode:overlay}}
</style></head><body><div class="stage">
  <div class="blob" style="left:-180px;top:560px;width:900px;height:700px;background:#0B5ED7;opacity:.55"></div>
  <div class="blob" style="left:1300px;top:-260px;width:900px;height:640px;background:#2f8cff;opacity:.45"></div>
  <div class="blob" style="left:700px;top:820px;width:900px;height:420px;background:#0B5ED7;opacity:.35"></div>
  <svg class="ribbon" viewBox="0 0 2400 600" preserveAspectRatio="none">
    <defs><linearGradient id="g" x1="0" x2="1">
      <stop offset="0" stop-color="#0B5ED7" stop-opacity="0"/><stop offset=".25" stop-color="#1f7bff"/>
      <stop offset=".5" stop-color="#7FD1FF"/><stop offset=".75" stop-color="#1f7bff"/>
      <stop offset="1" stop-color="#0B5ED7" stop-opacity="0"/></linearGradient></defs>
    <path d="M0,360 C380,120 720,520 1120,300 S1820,80 2400,330 L2400,420 C1820,190 1520,560 1120,420 S380,300 0,470 Z" fill="url(#g)" opacity=".8"/>
    <path d="M0,250 C500,420 900,160 1300,260 S2000,420 2400,200" stroke="#9fdcff" stroke-width="26" fill="none" opacity=".55"/>
  </svg>
  <div class="eyebrow"></div>
  <div class="stack">{''.join(stack)}</div>
  {''.join(cards)}
  <div class="footline"></div>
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


def render_background(work: Path) -> Path:
    (work / "bg.html").write_text(background_html())
    (work / "render.js").write_text(RENDER_JS)
    out = work / "bg.jpg"
    subprocess.run(["node", str(work / "render.js"), str(work / "bg.html"), str(out)], check=True,
                   cwd=work)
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
        w, h = CW - 2 * PAD, PH_H
        sp = etree.fromstring(f"""
<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
      xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
 <p:nvSpPr><p:cNvPr id="{100 + i}" name="Photo produit {i + 1}"/>
  <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="pic" sz="quarter" idx="{20 + i}"/></p:nvPr></p:nvSpPr>
 <p:spPr><a:xfrm><a:off x="{Inches(x)}" y="{Inches(y)}"/><a:ext cx="{Inches(w)}" cy="{Inches(h)}"/></a:xfrm>
  <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 8500"/></a:avLst></a:prstGeom>
  <a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>
 <p:txBody><a:bodyPr lIns="91440" rIns="91440" anchor="ctr"><a:normAutofit/></a:bodyPr>
  <a:lstStyle><a:lvl1pPr marL="0" indent="0" algn="ctr"><a:buNone/>
   <a:defRPr sz="1050"><a:solidFill><a:srgbClr val="{ICE}"/></a:solidFill>
   <a:latin typeface="{font}"/></a:defRPr></a:lvl1pPr></a:lstStyle>
  <a:p><a:r><a:rPr lang="fr-FR"/><a:t>Photo produit {i + 1} – cliquer sur l'icône (PNG détouré idéal)</a:t></a:r></a:p></p:txBody>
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

    def run(self, p, text, size, color=WHITE, bold=False, spacing=None, font=None):
        r = p.add_run()
        r.text = text
        f = r.font
        f.size, f.bold, f.name = Pt(size), bold, font or self.font
        f.color.rgb = RGBColor.from_string(color)
        if spacing is not None:
            r.font._element.set("spc", str(spacing))
        return r

    def line(self, x, y, w, h, text, size, color=WHITE, bold=False, align=PP_ALIGN.LEFT,
             anchor=MSO_ANCHOR.TOP, spacing=None, name="Texte"):
        tf = self.box(x, y, w, h, name, anchor)
        p = tf.paragraphs[0]
        p.alignment = align
        self.run(p, text, size, color, bold, spacing)
        return tf


def bullets(tf, items, size, font, lh_pt):
    for k, txt in enumerate(items):
        p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        pPr = p._p.get_or_add_pPr()
        pPr.set("marL", str(Emu(Inches(0.2))))
        pPr.set("indent", str(-Emu(Inches(0.2))))
        ln = etree.SubElement(pPr, qn("a:lnSpc"))
        etree.SubElement(ln, qn("a:spcPts")).set("val", str(int(lh_pt * 100)))
        clr = etree.SubElement(pPr, qn("a:buClr"))
        etree.SubElement(clr, qn("a:srgbClr")).set("val", CYAN)
        etree.SubElement(pPr, qn("a:buSzPct")).set("val", "100000")
        etree.SubElement(pPr, qn("a:buFont")).set("typeface", "Arial")
        etree.SubElement(pPr, qn("a:buChar")).set("char", "›")
        r = p.add_run()
        r.text = txt
        r.font.size, r.font.name = Pt(size), font
        r.font.color.rgb = RGBColor.from_string("E8F3FF")


def build(out: Path, font: str, bold_font: str):
    with tempfile.TemporaryDirectory() as d:
        work = Path(d)
        bg = render_background(work)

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
        T.line(MX, 0.42, 2.35, 0.34, "RSNA 2026  ·  RECAP", 10, WHITE, True, PP_ALIGN.CENTER,
               MSO_ANCHOR.MIDDLE, spacing=200, name="Surtitre")
        tf = T.box(MX, 0.84, 7.2, 0.62, "Titre", MSO_ANCHOR.TOP)
        T.run(tf.paragraphs[0], "Les nouveautés Philips ", 30, WHITE, True, spacing=-40, font=bold_font)
        T.run(tf.paragraphs[0], "à retenir", 30, CYAN, True, spacing=-40, font=bold_font)
        tf = T.box(7.55, 0.86, 3.25, 0.55, "Introduction", MSO_ANCHOR.BOTTOM)
        T.run(tf.paragraphs[0], "Trois innovations présentées à Chicago : "
              "leurs avantages clés et le message à porter auprès de nos clients.", 10, ICE)

        # ---------------- 3 cartes produit
        for i in range(3):
            x0 = card_x(i)
            xi, wi = x0 + PAD, CW - 2 * PAD
            n = i + 1
            T.line(xi, CY + R_TOP - 0.02, 0.8, CAT_H, f"0{n}", 13, CYAN, True, anchor=MSO_ANCHOR.MIDDLE,
                   spacing=100, name=f"P{n} – Numéro")
            T.line(x0 + CW - PAD - CAT_W, CY + R_TOP - 0.02, CAT_W, CAT_H, "MODALITÉ", 8.5, WHITE, True,
                   PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, spacing=150, name=f"P{n} – Catégorie")
            T.line(xi, CY + NAME_Y, wi, 0.38, f"Nom du produit {n}", 19, WHITE, True, spacing=-20,
                   name=f"P{n} – Nom").paragraphs[0].runs[0].font.name = bold_font
            T.line(xi, CY + TAG_Y, wi, 0.3, "Accroche : le bénéfice principal en une ligne", 10.5, CYAN,
                   name=f"P{n} – Accroche")
            tf = T.box(xi, CY + BEN_Y, wi, BEN_LH * BEN_N + 0.02, f"P{n} – Avantages", autofit=True)
            bullets(tf, [f"Avantage {k + 1} : formulation courte et concrète" for k in range(BEN_N)],
                    10, font, BEN_LH * 72)
            tf = T.box(xi + 0.2, CY + KEY_Y, wi - 0.4, KEY_H, f"P{n} – Message clé", MSO_ANCHOR.MIDDLE)
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            T.run(p, "MESSAGE CLÉ", 7, BLUE, True, spacing=200)
            p = tf.add_paragraph()
            p.alignment = PP_ALIGN.CENTER
            T.run(p, "La phrase à retenir sur ce produit", 10.5, INK, True, font=bold_font)

        # ---------------- pied de page
        T.line(MX, 7.22, 7, 0.2, "Philips internal use only  ·  © 2026 Koninklijke Philips N.V.",
               7.5, "8FA9D6", name="Mention")
        T.line(SW - MX - 4, 7.2, 4, 0.22, "PHILIPS", 11, WHITE, True, PP_ALIGN.RIGHT, spacing=400,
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
    ap.add_argument("--font", default="Segoe UI")
    ap.add_argument("--bold-font", default="Segoe UI")
    a = ap.parse_args()
    print(build(Path(a.out), a.font, a.bold_font))
