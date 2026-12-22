"""Gabarit « RSNA 2026 » : 6 slides dans la direction artistique du one-slider.

    python3 tools/rsna_deck.py [--font "Neue Frutiger World"] [--photos livrables/photos]
                               [--out livrables/RSNA_2026_Deck_Template.pptx]

1. Au programme   2. RSNA en un coup d'œil   3. Les 5 tendances
4. Les 6 concurrents   5. Comment répondre   6. Petit lexique

- 6 mises en page réutilisables (Nouvelle diapositive) : fond + espaces réservés de texte.
- Logo et mention de confidentialité : une seule fois, dans le masque.
- Visuels calculés (canvas) : anneau de points, sinogramme, détecteur, hélice. Aucune image tierce.
- Aucune donnée de marché ni de produit dans ce script : textes d'exemple uniquement.
  Les définitions du lexique sont génériques et restent à valider.
"""
import argparse, hashlib, json, math, os, re, shutil, subprocess, tempfile
from pathlib import Path
from xml.sax.saxutils import escape

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

from rsna_one_slider import (BODY, FOOT_Y, GREY, INK, LIGHT, MX, PX, RENDER_JS, ROOT, SH, SW, bar, bg_to_jpeg,
                             fit, frosted_crop, glass_panel, hairline, load_product, set_bg_picture)

NS = ('xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')
CW = SW - 2 * MX

# ------------------------------------------------------------------ visuels (canvas, unités = px 1920x1080)
JS = """
const cv=document.getElementById('c'),g=cv.getContext('2d');g.scale(2,2);
let sd=7;const rnd=()=>{sd=(sd*16807)%2147483647;return sd/2147483647};
// anneau de points en spirale
function ring(cx,cy,r0,r1,rows,n,tw,lx,ly,a){
  for(let i=0;i<rows;i++){const t=i/(rows-1),r=r0*Math.pow(r1/r0,t);
    for(let k=0;k<n;k++){const th=2*Math.PI*k/n+tw*t+(i%2)*Math.PI/n,x=cx+r*Math.cos(th),y=cy+r*Math.sin(th);
      const lit=Math.max(0,(Math.cos(th)*lx+Math.sin(th)*ly+1)/2);
      const al=a*(0.10+0.90*Math.pow(lit,1.6))*Math.pow(Math.sin(Math.PI*(0.08+0.84*t)),.7);
      const s=2*Math.PI*r/n*0.24*(0.65+0.35*Math.sin(Math.PI*t));
      g.fillStyle=`rgba(${190+60*lit|0},${212+38*lit|0},255,${al})`;
      g.beginPath();g.arc(x,y,s,0,7);g.fill();}}}
// sinogramme : projections analytiques d'un fantôme d'ellipses (angle = vertical, détecteur = horizontal)
function sino(x0,w,h,fade){
  const E=[[0,0,.80,.60,0,1],[0,0,.75,.55,0,-.72],[-.34,.02,.20,.33,.15,-.22],[.34,.02,.20,.33,-.15,-.22],
    [.02,.36,.09,.09,0,1.3],[.05,-.14,.14,.11,.4,.45],[-.62,.05,.035,.09,0,1.5],[.62,.05,.035,.09,0,1.5],
    [-.45,-.36,.05,.03,.6,1.5],[.45,-.36,.05,.03,-.6,1.5],[-.30,.12,.03,.03,0,1.6],[.28,-.10,.022,.022,0,1.9]];
  const W=w*2,H=h*2,im=g.createImageData(W,H),d=im.data,row=new Float32Array(W);
  for(let y=0;y<H;y++){const th=y/H*Math.PI*1.55+.35,c=Math.cos(th),s=Math.sin(th);row.fill(0);
    for(const [ex,ey,a,b,p,v] of E){const A=Math.hypot(a*Math.cos(th-p),b*Math.sin(th-p)),c0=ex*c+ey*s;
      for(let x=0;x<W;x++){const u=(x/W-.5)*2.0-c0,q=A*A-u*u;if(q>0)row[x]+=2*v*a*b*Math.sqrt(q)/(A*A);}}
    for(let x=0;x<W;x++){let v=Math.max(0,Math.min(1,row[x]/1.05));v=Math.pow(v,1.35);
      const f=Math.min(1,Math.max(0,x/W/fade)),i=4*(y*W+x);
      d[i]=20+225*Math.pow(v,1.5);d[i+1]=70+175*v;d[i+2]=200+55*v;d[i+3]=255*Math.min(1,v*1.25)*f*f*(3-2*f)*.92;}}
  const o=document.createElement('canvas');o.width=W;o.height=H;o.getContext('2d').putImageData(im,0,0);
  g.drawImage(o,x0,0,w,h);}
// matrice de détecteur vue en perspective, quelques pixels touchés par un photon
function detector(W,H){
  const P=(u,v)=>{const z=1/(0.42+v*0.95);return [W*.60+(u-.5)*W*1.25*z, H*1.16-(z-.55)*H*.70]};
  const N=46,M=24;
  for(let j=0;j<M;j++)for(let i=0;i<N;i++){const u=i/N,v=j/M,m=.12/N,k=.12/M;
    const q=[P(u+m,v+k),P(u+1/N-m,v+k),P(u+1/N-m,v+1/M-k),P(u+m,v+1/M-k)];
    const dd=Math.hypot((u-.66)*1.5,(v-.42)*1.1),hit=rnd()<.42*Math.exp(-dd*dd*9);
    g.fillStyle=hit?`rgba(235,243,255,${.55+.45*rnd()})`:`rgba(90,140,255,${.07+.34*Math.exp(-dd*dd*7)})`;
    if(hit){g.shadowColor='rgba(150,190,255,.95)';g.shadowBlur=26}
    g.beginPath();q.forEach((p,n)=>n?g.lineTo(...p):g.moveTo(...p));g.fill();g.shadowBlur=0;}}
// trajectoire hélicoïdale du tube autour de la table
function helix(W,H){const T=9,S=2600,L=16;
  for(const front of [0,1])for(let l=0;l<L;l++){let px,py;
    for(let i=0;i<=S;i++){const t=i/S,a=t*T*2*Math.PI+l*.055,z=Math.sin(a);
      const x=W*(.02+t*1.02)+z*W*.04,y=H*.25+Math.cos(a)*H*.19*(1+.10*z);
      if(i&&(z>0)==!!front){const e=Math.pow(Math.max(0,1-Math.abs(t-.66)*1.5),1.3);
        g.strokeStyle=`rgba(${front?225:110},${front?237:155},255,${(front?.85:.5)*(.10+.90*e)*(1-l/L*.8)})`;
        g.lineWidth=front?1.5:1;g.beginPath();g.moveTo(px,py);g.lineTo(x,y);g.stroke();}
      px=x;py=y;}}}
"""


def page(lights="", js="", w=1920, h=1080, extra=""):
    """Fond commun : marine #00126E + lumières + visuel canvas."""
    return f"""<!doctype html><html><head><meta charset="utf-8"><style>
*{{margin:0;padding:0;box-sizing:border-box}}html,body{{width:1920px;height:1080px;overflow:hidden}}
.stage{{position:absolute;left:0;top:0;width:{w}px;height:{h}px;overflow:hidden;
 background:radial-gradient(140% 120% at 0% 0%,#001a85 0%,#00126E 45%,#000d55 100%)}}
.b{{position:absolute;border-radius:50%}}canvas{{position:absolute;left:0;top:0;width:{w}px;height:{h}px}}
.grain{{position:absolute;inset:0;opacity:.07;mix-blend-mode:overlay}}</style></head><body><div class="stage">
{lights}<canvas id="c" width="{w * 2}" height="{h * 2}"></canvas>{extra}
<svg class="grain" width="1920" height="1080"><filter id="n"><feTurbulence type="fractalNoise" baseFrequency=".9" numOctaves="2" stitchTiles="stitch"/></filter>
<rect width="100%" height="100%" filter="url(#n)"/></svg></div><script>{JS}{js}</script></body></html>"""


def light(cx, cy, w, h, color, blur, op):
    return (f'<div class="b" style="left:{cx - w / 2}px;top:{cy - h / 2}px;width:{w}px;height:{h}px;'
            f'background:{color};filter:blur({blur}px);opacity:{op}"></div>')


def studio(cx, cy, k=1.0):
    return (light(cx, cy, 1000 * k, 900 * k, "#0B3FC4", 140, .9) + light(cx + 40, cy, 640 * k, 580 * k, "#4f86ff", 120, .75)
            + light(cx + 60, cy + 10, 340 * k, 340 * k, "#d6e4ff", 95, .65))


DEEP = light(450, 1070, 1500, 700, "#000a45", 140, .8)
FLOOR = ('<div style="position:absolute;left:0;right:0;bottom:0;height:260px;'
         'background:linear-gradient(180deg,rgba(0,10,69,0),rgba(0,10,69,.88) 75%)"></div>')
SHADOW = ('<div style="position:absolute;left:{x}px;top:{y}px;width:{w}px;height:{h}px;border-radius:50%;'
          'background:radial-gradient(closest-side,rgba(0,4,30,.75),rgba(0,4,30,0));filter:blur(8px)"></div>')


def shadow(rect):
    x, y, w, h = (v * PX for v in rect)
    return SHADOW.format(x=x + w * .04, y=y + h - 26, w=w * .94, h=46)


def render(work, name, html, size=(1920, 1080), clear_bg=False):
    (work / "render.js").write_text(RENDER_JS.replace("type: 'png'", "type: 'png', omitBackground: true") if clear_bg else RENDER_JS)
    (work / f"{name}.html").write_text(html)
    out = work / f"{name}.png"
    cache = os.environ.get("RSNA_CACHE")         # facultatif : dossier où garder les rendus entre deux essais
    kept = Path(cache) / (hashlib.sha1((html + str(size)).encode()).hexdigest() + ".png") if cache else None
    if kept and kept.exists():
        return Path(shutil.copy(kept, out))
    subprocess.run(["node", str(work / "render.js"), str(work / f"{name}.html"), str(out)], check=True, cwd=work)
    if size != (1920, 1080):
        Image.open(out).crop((0, 0, size[0] * 2, size[1] * 2)).save(out)
    if kept:
        kept.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy(out, kept)
    return out


# ------------------------------------------------------------------ masque, thème, mises en page
def setup_theme(prs, font):
    part = prs.slide_master.part.part_related_by(
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme")
    x = part.blob.decode("utf-8")
    colors = dict(dk1="00126E", lt1="FFFFFF", dk2="000D55", lt2="D3D6DB", accent1="0B5ED7", accent2="4F86FF",
                  accent3="D6E4FF", accent4="B4B9C1", accent5="0B3FC4", accent6="8E949E", hlink="FFFFFF", folHlink="D3D6DB")
    for k, v in colors.items():
        x = re.sub(rf"<a:{k}>.*?</a:{k}>", f'<a:{k}><a:srgbClr val="{v}"/></a:{k}>', x, flags=re.S)
    x = re.sub(r'(<a:(?:major|minor)Font>\s*<a:latin typeface=")[^"]*', lambda m: m.group(1) + escape(font), x)
    part._blob = x.encode("utf-8")
    # fond sombre : le texte par défaut (tx1) doit être blanc
    cm = prs.slide_master._element.find(qn("p:clrMap"))
    for k, v in dict(bg1="dk1", tx1="lt1", bg2="dk2", tx2="lt2").items():
        cm.set(k, v)


def sp(tree, id_, name, x, y, w, h, size, color, bold=False, ph=None, prompt="", anchor="t", algn="l", lh=None, field=None):
    """Forme texte pour masque / mise en page ; ph = attributs de l'espace réservé."""
    pr = (f'<a:lnSpc><a:spcPct val="{lh}000"/></a:lnSpc>' if lh else "") + '<a:spcBef><a:spcPts val="0"/></a:spcBef><a:buNone/>'
    rp = (f'sz="{int(size * 100)}" b="{int(bold)}"', f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
          '<a:latin typeface="+mn-lt"/>')
    run = (f'<a:fld id="{{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}}" type="slidenum"><a:rPr lang="fr-FR"/><a:t>‹N°›</a:t></a:fld>'
           if field else f'<a:r><a:rPr lang="fr-FR"/><a:t>{escape(prompt)}</a:t></a:r>')
    tree.append(etree.fromstring(f"""<p:sp {NS}><p:nvSpPr><p:cNvPr id="{id_}" name="{escape(name)}"/>
<p:cNvSpPr{'' if ph else ' txBox="1"'}>{'<a:spLocks noGrp="1"/>' if ph else ''}</p:cNvSpPr><p:nvPr{' userDrawn="1"' if not ph else ''}>{f'<p:ph {ph}/>' if ph else ''}</p:nvPr></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="{Inches(x)}" y="{Inches(y)}"/><a:ext cx="{Inches(w)}" cy="{Inches(h)}"/></a:xfrm>
<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="{anchor}"><a:normAutofit/></a:bodyPr>
<a:lstStyle><a:lvl1pPr marL="0" indent="0" algn="{algn}">{pr}<a:defRPr {rp[0]}>{rp[1]}</a:defRPr></a:lvl1pPr></a:lstStyle>
<a:p>{run}</a:p></p:txBody></p:sp>"""))


def clear(tree):
    for el in list(tree)[2:]:
        tree.remove(el)


class Page:
    """Une mise en page + la slide d'exemple : t() crée l'espace réservé et y met le texte."""

    def __init__(self, prs, index, name, bg, title, intro):
        self.prs, self.layout = prs, prs.slide_layouts[index]
        self.layout.name = name
        self.tree, self.items, self.n = self.layout.shapes._spTree, [], 0
        clear(self.tree)
        for old in self.layout._element.cSld.findall(qn("p:bg")):
            self.layout._element.cSld.remove(old)
        self.layout._element.attrib.pop("type", None)
        set_bg_picture(self.layout, bg)
        self.t("Surtitre", MX, .5, 5, .22, 11, GREY, "RSNA 2026 · Recap")
        self.t("Titre", MX, .74, 9, .58, 32, INK, title, title_ph=True)
        self.t("Introduction", MX, 1.36, 7.5, .3, 14, GREY, intro)
        self.t("Source", MX, FOOT_Y, 9.2, .14, 7, LIGHT, "Source : [document, date, pages].")

    def t(self, name, x, y, w, h, size, color, text, bold=False, title_ph=False, **k):
        self.n += 1
        idx = 0 if title_ph else 20 + self.n
        sp(self.tree, 100 + self.n, name, x, y, w, h, size, color, bold,
           ph='type="title"' if title_ph else f'type="body" sz="quarter" idx="{idx}"', prompt=text, **k)
        self.items.append((idx, name, text))

    def line(self, x, y, w, hero=False, name="Filet"):
        hairline(_Shapes(self.layout), x, y, w, name=name, alpha=1.0 if hero else .32, weight=1.75 if hero else .75)

    def diag(self, x1, y1, x2, y2):
        from pptx.shapes.connector import Connector
        id_ = 500 + len(self.tree)
        el = self.tree.add_cxnSp(id_, "Repère", MSO_CONNECTOR.STRAIGHT, Inches(min(x1, x2)), Inches(min(y1, y2)),
                                 Inches(abs(x2 - x1)), Inches(abs(y2 - y1)), x2 < x1, y2 < y1)
        c = Connector(el, None)
        c.line.width = Pt(.75)
        c.line.color.rgb = RGBColor(255, 255, 255)
        etree.SubElement(c.line._get_or_add_ln().find(qn("a:solidFill"))[0], qn("a:alpha")).set("val", "32000")
        el.remove(el.find(qn("p:style")))

    def slide(self, notes):
        s = self.prs.slides.add_slide(self.layout)
        by = {p.placeholder_format.idx: p for p in s.placeholders}
        for idx, name, text in self.items:
            by[idx].text_frame.text = text
            by[idx].name = name
        s.notes_slide.notes_text_frame.text = notes
        return s


class _Shapes:
    """Donne à une mise en page l'API add_connector des slides."""

    def __init__(self, layout):
        self.shapes = self
        self._tree = layout.shapes._spTree

    def add_connector(self, kind, x1, y1, x2, y2):
        from pptx.shapes.connector import Connector
        id_ = 500 + len(self._tree)
        el = self._tree.add_cxnSp(id_, "Filet", kind, x1, y1, x2 - x1, y2 - y1, False, False)
        return Connector(el, None)


def picture_behind(slide, png, rect, name, descr):
    pic = slide.shapes.add_picture(str(png), *(Inches(v) for v in rect))
    pic.name = name
    pic._element.nvPicPr.cNvPr.set("descr", descr)
    slide.shapes._spTree.remove(pic._element)
    n = sum(1 for e in slide.shapes._spTree if e.tag == qn("p:pic") or e.get("back"))
    slide.shapes._spTree.insert(2 + n, pic._element)
    return pic


def behind_text(slide, *shapes):
    """Place des formes juste après les images, sous les textes."""
    tree = slide.shapes._spTree
    for s in shapes:
        tree.remove(s._element)
    pos = 2 + sum(1 for e in tree if e.tag == qn("p:pic"))
    for k, s in enumerate(shapes):
        tree.insert(pos + k, s._element)


def scrim(slide, rect, name):
    """Voile marine dégradé : garde le texte lisible, même si l'image est remplacée."""
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, *(Inches(v) for v in rect))
    s.name = name
    s.line.fill.background()
    s.shadow.inherit = False
    sp_ = s._element.spPr
    grad = etree.fromstring(f'<a:gradFill {NS} rotWithShape="1"><a:gsLst>'
                            '<a:gs pos="0"><a:srgbClr val="000D55"><a:alpha val="0"/></a:srgbClr></a:gs>'
                            '<a:gs pos="55000"><a:srgbClr val="000D55"><a:alpha val="72000"/></a:srgbClr></a:gs>'
                            '<a:gs pos="100000"><a:srgbClr val="000D55"><a:alpha val="92000"/></a:srgbClr></a:gs>'
                            '</a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>')
    sp_.insert(list(sp_).index(sp_.find(qn("a:prstGeom"))) + 1, grad)
    return s


# ------------------------------------------------------------------ slides
def s_agenda(prs, work, *_):
    bg = render(work, "agenda", page(studio(1590, 560, 1.0) + DEEP,
                                     "ring(1600,560,215,640,17,84,.95,.55,-.65,1)", extra=FLOOR))
    P = Page(prs, 0, "RSNA – Au programme", bg_to_jpeg(bg, work / "agenda.jpg"), "Au programme",
             "Le marché du scanner expliqué simplement, en six étapes.")
    rows = [("1", "coup d'œil sur le RSNA 2026", "Le salon en quelques chiffres, et une notion pour bien démarrer"),
            ("5", "grandes tendances du marché CT", "Ce qui fait bouger le scanner aujourd'hui"),
            ("3", "solutions Philips", "Ce que nous avons présenté, dont une nouveauté"),
            ("6", "concurrents et leurs annonces", "Ce qu'ils ont montré, et ce que ça veut dire"),
            ("4", "réponses face à la concurrence", "Les arguments à avoir en tête devant un client"),
            ("8", "mots pour parler CT", "Le petit lexique à garder sous la main")]
    y0, st = 1.98, .83
    for i, (n, a, b) in enumerate(rows):
        y = y0 + i * st
        P.line(MX, y, 6.0)
        P.t(f"Chapitre {i + 1} – Nombre", MX, y + .06, .95, .7, 40, INK, n, anchor="ctr")
        P.t(f"Chapitre {i + 1} – Titre", 1.42, y + .12, 5.3, .34, 19, INK, a, True)
        P.t(f"Chapitre {i + 1} – Détail", 1.42, y + .47, 5.3, .25, 12, GREY, b)
    P.slide("Le grand nombre et le titre se lisent d'une traite : « 5 grandes tendances du marché CT ». "
            "Si le nombre d'éléments change, changez le chiffre.")


def s_glance(prs, work, *_):
    bg = render(work, "glance", page(light(1500, 420, 900, 900, "#0B3FC4", 150, .7) + DEEP, "sino(900,1020,1080,.42)", extra=FLOOR))
    P = Page(prs, 1, "RSNA – En un coup d'œil", bg_to_jpeg(bg, work / "glance.jpg"), "RSNA 2026 en un coup d'œil",
             "Le grand rendez-vous de la radiologie, à Chicago.")
    P.t("Grand chiffre", MX, 1.9, 6.5, 1.75, 125, INK, "00 000", anchor="ctr")
    P.t("Grand chiffre – Légende", MX, 3.72, 6.3, .6, 18, INK, "Ce que ce chiffre veut dire, en une phrase simple")
    for i in range(3):
        x = MX + i * 2.12
        P.line(x, 4.8, 1.85)
        P.t(f"Chiffre {i + 2}", x, 4.93, 1.9, .75, 46, INK, "000", anchor="ctr")
        P.t(f"Chiffre {i + 2} – Légende", x, 5.75, 1.85, .7, 13, GREY, "Légende courte, deux lignes au plus")
    gx, gy, gw, gh = panel = (7.85, 2.5, 4.88, 3.3)
    ix, iw = gx + .34, gw - .68
    P.t("Notion – Rubrique", ix, gy + .3, iw, .24, 12, GREY, "Une notion à comprendre")
    P.t("Notion – Nom", ix, gy + .56, iw, .45, 25, INK, "Nom de la notion", True)
    P.t("Notion – Explication", ix, gy + 1.12, iw, 1.2, 14, BODY,
        "Expliquez-la comme à quelqu'un qui découvre le scanner : ce que c'est, à quoi ça sert, "
        "et pourquoi on en a beaucoup parlé cette année.", lh=105)
    P.t("Notion – En clair", ix, gy + 2.42, iw, .62, 15, INK, "En clair : la phrase à retenir, sans jargon.", True)
    P.t("Légende du visuel", gx, 5.95, gw, .4, 11, GREY,
        "En fond, un sinogramme : les données brutes du scanner, avant que l'ordinateur en fasse une image.")
    s = P.slide("Un chiffre dominant, trois chiffres d'appui, une notion. Choisissez le chiffre le plus parlant pour "
                "un public non spécialiste. Le panneau de verre floute le fond : ne le déplacez pas.")
    blank = Image.new("RGBA", (4, 4), (0, 0, 0, 0))
    before = len(s.shapes._spTree)
    veil = glass_panel(s, panel, frosted_crop(bg, blank, (0, 0, .02, .02), panel, work / "f.png"))
    pic = s.shapes._spTree[before]
    # voile un peu plus dense : le sinogramme est lumineux
    fill = veil._element.spPr.find(qn("a:solidFill"))[0]
    fill.set("val", "00126E")
    fill.find(qn("a:alpha")).set("val", "50000")
    tree = s.shapes._spTree
    tree.remove(pic), tree.remove(veil._element)
    tree.insert(2, pic), tree.insert(3, veil._element)


def s_trends(prs, work, *_):
    bg = render(work, "trends", page(light(1500, 1000, 1100, 500, "#0B3FC4", 150, .45) + DEEP))
    ha = 2.92
    ra, rb = (0, 1.86, 7.5, ha), (7.6, 1.86, SW - 7.6, ha)
    pa, pb = [(round(r[2] * PX), round(r[3] * PX)) for r in (ra, rb)]
    a = render(work, "tr_a", page(light(pa[0] * .68, 120, 700, 420, "#0B3FC4", 90, .9), f"detector({pa[0]},{pa[1]})", *pa), pa)
    b = render(work, "tr_b", page(light(pb[0] * .66, 150, 560, 380, "#0B3FC4", 90, .9), f"helix({pb[0]},{pb[1]})", *pb), pb)
    P = Page(prs, 2, "RSNA – 5 tendances", bg_to_jpeg(bg, work / "trends.jpg"), "Les 5 grandes tendances du marché CT",
             "Deux mouvements de fond, trois à suivre de près.")
    for i, r in enumerate((ra, rb)):
        x = MX if i == 0 else r[0] + .35
        w = 6.3 if i == 0 else SW - MX - x
        y = r[1] + r[3]
        P.t(f"Tendance {i + 1} – Titre", x, y - 1.6, w, .42, 24, INK, f"{i + 1}. Nom de la tendance", True)
        P.t(f"Tendance {i + 1} – Explication", x, y - 1.12, w, .5, 14, BODY,
            "Ce qui change sur le marché, en une ou deux phrases simples et concrètes.")
        P.t(f"Tendance {i + 1} – En clair", x, y - .5, w, .28, 14, INK, "En clair : ce que ça change pour l'hôpital.", True)
    cw, gap = 3.78, (CW - 3 * 3.78) / 2
    for i in range(3):
        x, y = MX + i * (cw + gap), 5.12
        P.line(x, y, cw)
        P.t(f"Tendance {i + 3} – Titre", x, y + .14, cw, .32, 17, INK, f"{i + 3}. Nom de la tendance", True)
        P.t(f"Tendance {i + 3} – Explication", x, y + .52, cw, .46, 13, GREY,
            "Ce qui change sur le marché, en une ou deux phrases simples.")
        P.t(f"Tendance {i + 3} – En clair", x, y + 1.1, cw, .46, 13, INK, "En clair : ce que ça change pour l'hôpital.")
    s = P.slide("Mettez en haut les deux tendances les plus importantes. Visuels remplaçables : clic droit > Changer "
                "l'image. À gauche une matrice de détecteur, à droite la trajectoire en hélice du tube autour du patient.")
    picture_behind(s, bg_to_jpeg(a, work / "a.jpg"), ra, "Visuel tendance 1", "Matrice de détecteur touchée par des photons")
    picture_behind(s, bg_to_jpeg(b, work / "b.jpg"), rb, "Visuel tendance 2", "Trajectoire hélicoïdale du tube à rayons X")
    behind_text(s, scrim(s, (ra[0], ra[1] + .5, ra[2], ha - .5), "Voile tendance 1"),
                scrim(s, (rb[0], rb[1] + .5, rb[2], ha - .5), "Voile tendance 2"))


def arc(slide, cx, cy, r, a0, a1, on, name):
    """Arc natif (degrés, 0 = droite, sens horaire)."""
    sh = slide.shapes.add_shape(MSO_SHAPE.ARC, Inches(cx - r), Inches(cy - r), Inches(2 * r), Inches(2 * r))
    sh.name = name
    av = sh._element.spPr.find(qn("a:prstGeom")).find(qn("a:avLst"))
    for old in list(av):
        av.remove(old)
    for k, v in (("adj1", a0), ("adj2", a1)):
        etree.SubElement(av, qn("a:gd"), name=k, fmla=f"val {round(v % 360 * 60000)}")
    sh.fill.background()
    sh.line.width = Pt(9)
    sh.line.color.rgb = RGBColor(255, 255, 255)
    if not on:
        etree.SubElement(sh.line._get_or_add_ln().find(qn("a:solidFill"))[0], qn("a:alpha")).set("val", "16000")
    sh.shadow.inherit = False
    return sh


STATUS = {1: "En développement (WIP)", 2: "Autorisation en cours", 3: "Commercialisé"}


def s_rivals(prs, work, *_):
    """Six annonces autour d'un statif : plus le secteur est rempli, plus le produit est proche de l'hôpital."""
    cx, cy = SW / 2, 4.32
    X, Y = cx * PX, cy * PX
    bg = render(work, "rivals", page(studio(X - 40, Y, .72) + DEEP, f"ring({X},{Y},{1.0 * PX},{1.5 * PX},6,72,.5,.4,-.6,.55)"))
    P = Page(prs, 3, "RSNA – Annonces des concurrents", bg_to_jpeg(bg, work / "rivals.jpg"), "Ce que la concurrence a annoncé",
             "Six constructeurs, leur nouveauté, et ce qu'il faut en comprendre.")
    w, tops = 3.55, (1.98, 3.68, 5.38)
    P.t("Mode de lecture", cx - .82, cy - .55, 1.64, 1.1, 13, INK, "Plus l'arc est rempli, plus c'est proche de l'hôpital", True,
        anchor="ctr", algn="ctr")
    sectors = []
    for i in range(6):
        left, y = i < 3, tops[i % 3]
        x = MX if left else SW - MX - w
        mid = {(True, 0): 240, (True, 1): 180, (True, 2): 120, (False, 0): 300, (False, 1): 0, (False, 2): 60}[left, i % 3]
        ex, ey = cx + 2.24 * math.cos(math.radians(mid)), cy + 2.24 * math.sin(math.radians(mid))
        P.line(x, y, w)
        P.diag(x + w if left else x, y, ex, ey)
        P.t(f"Concurrent {i + 1} – Nom", x, y + .11, w, .3, 17, INK, f"Concurrent {i + 1}", True)
        P.t(f"Concurrent {i + 1} – Nouveauté", x, y + .43, w, .25, 14, INK, "Nom du produit ou de la technologie")
        P.t(f"Concurrent {i + 1} – Ce que ça veut dire", x, y + .71, w, .46, 13, GREY,
            "En clair : l'explication en une phrase, comme à un client.")
        lvl = (3, 2, 1, 3, 1, 2)[i]
        P.t(f"Concurrent {i + 1} – Statut", x, y + 1.21, w, .24, 13, INK, STATUS[lvl], True)
        sectors.append((mid, lvl))
    s = P.slide("Statut : 1 arc plein = en développement (WIP), 2 = autorisation en cours, 3 = commercialisé. "
                "Pour changer un statut, cliquez sur l'arc puis Format > Contour : blanc plein, ou blanc transparent à 84 %. "
                "Changez aussi le libellé. Chaque affirmation sur un concurrent doit avoir sa source en bas de page.")
    for i, (mid, lvl) in enumerate(sectors):
        arcs = [arc(s, cx, cy, 1.66 + .22 * k, mid - 26, mid + 26, k < lvl, f"Arc {k + 1}") for k in range(3)]
        g = s.shapes.add_group_shape(arcs)
        g.name = f"Concurrent {i + 1} – Jauge de statut"
        g._element.nvGrpSpPr.cNvPr.set("descr", f"Statut : {STATUS[lvl]}")


def s_answers(prs, work, ims, _):
    """La machine projette quatre faisceaux : une réponse par faisceau."""
    rect = fit(ims[2], (.3, 2.35, 5.0, 4.0))
    x, y, w, h = rect
    ox, oy = x + .765 * w, y + .52 * h
    y0, bh, st, bx = 1.95, 1.1, 1.235, 6.15
    js = f"""
const O=[{ox * PX},{oy * PX}];g.lineWidth=1.2;g.beginPath();g.rect(O[0]+80,0,1920,1080);g.clip();
for(let i=0;i<4;i++){{const t=({y0}+i*{st})*144,b=t+{bh}*144,X={bx}*144;
  let f=g.createLinearGradient(O[0],0,1920,0);
  f.addColorStop(0,'rgba(225,236,255,.95)');f.addColorStop(.16,'rgba(120,165,255,.62)');f.addColorStop(.34,'rgba(62,112,240,.50)');f.addColorStop(1,'rgba(30,80,215,.16)');
  g.fillStyle=f;g.beginPath();g.moveTo(...O);g.lineTo(X,t);g.lineTo(1920,t);g.lineTo(1920,b);g.lineTo(X,b);g.closePath();g.fill();
  f=g.createLinearGradient(O[0],0,1920,0);f.addColorStop(0,'rgba(255,255,255,.9)');f.addColorStop(.5,'rgba(255,255,255,.45)');f.addColorStop(1,'rgba(255,255,255,.05)');
  g.strokeStyle=f;for(const e of [t,b]){{g.beginPath();g.moveTo(...O);g.lineTo(X,e);g.lineTo(1920,e);g.stroke();}}}}"""
    bg = render(work, "answers", page(studio(ox * PX - 60, oy * PX, .8) + DEEP + shadow(rect), js))
    P = Page(prs, 4, "RSNA – Comment répondre", bg_to_jpeg(bg, work / "answers.jpg"), "Comment répondre à la concurrence",
             "Quatre réponses à avoir en tête, produit ou technologie.")
    for i in range(4):
        t = y0 + i * st
        P.t(f"Réponse {i + 1} – Face à", 6.4, t + .2, 2.75, .24, 13, GREY, "Face à : l'annonce")
        P.t(f"Réponse {i + 1} – Nom", 6.4, t + .46, 2.75, .42, 21, INK, "Produit ou techno", True)
        P.t(f"Réponse {i + 1} – Argument", 9.35, t + .13, 3.5, .46, 13, BODY, "Notre avantage, expliqué simplement et avec un exemple.")
        P.t(f"Réponse {i + 1} – À dire", 9.35, t + .7, 3.5, .26, 14, INK, "« La phrase à dire au client. »", True)
    s = P.slide("Chaque faisceau est une réponse : l'annonce visée, ce qu'on met en avant, l'argument, la phrase à dire. "
                "Photo remplaçable : clic droit > Changer l'image.")
    f = work / "p3.png"
    ims[2].save(f)
    picture_behind(s, f, rect, "Photo produit", "Scanner Philips")


# 8 dessins au trait de lumière, 403 x 158 px, reliés par un même rayon à mi-hauteur
DRAW = """
const E=['#ffffff','#8fe3ff','#b9a8ff','#6f97ff'],W=403,H=158,M=79;
const glow=(c,b)=>{g.shadowColor=c;g.shadowBlur=b*2};
const L=(x1,y1,x2,y2,c,w,b=8)=>{glow(c,b);g.strokeStyle=c;g.lineWidth=w;g.beginPath();g.moveTo(x1,y1);g.lineTo(x2,y2);g.stroke();g.shadowBlur=0};
const D=(x,y,r,c,b=9)=>{glow(c,b);g.fillStyle=c;g.beginPath();g.arc(x,y,r,0,7);g.fill();g.shadowBlur=0};
const Q=(x,y,w,h,c,b=0)=>{if(b)glow(c,b);g.fillStyle=c;g.fillRect(x,y,w,h);g.shadowBlur=0};
const spiral=(x,y)=>{const r=Math.hypot(x,y),a=Math.atan2(y,x);let v=0;for(let k=0;k<3;k++){const R=9+(a+Math.PI)*3.1+k*19.5;if(R<62)v=Math.max(v,Math.exp(-((r-R)**2)/14))}return v};
const T=[
()=>{ // photons comptés un par un
  const n=[3,5,2,6,4],e=[1,0,2,3,1];
  for(let r=0;r<5;r++){const y=19+r*30;for(let k=0;k<6;k++){const x=14+k*37+((r*53)%31);if(x<222)D(x,y,3.6,E[(r*2+k)%4])}
    Q(246,y-12,20,24,'rgba(190,210,255,.30)');Q(249,y-9,14,18,'#fff',7);
    for(let k=0;k<n[r];k++)Q(284+k*15,y-9,4,18,E[e[r]],3)}},
()=>{ // un rayon, plusieurs énergies
  L(0,M,150,M,'#fff',7,14);
  [[16,2],[58,0],[100,1],[142,3]].forEach(([y,c])=>{const f=g.createLinearGradient(150,0,W,0);f.addColorStop(0,'#fff');f.addColorStop(.35,E[c]);f.addColorStop(1,E[c]);
    glow(E[c],10);g.fillStyle=f;g.beginPath();g.moveTo(150,M-3);g.lineTo(W,y-7);g.lineTo(W,y+7);g.lineTo(150,M+3);g.fill();g.shadowBlur=0});D(150,M,9,'#fff',16)},
()=>{ // chaque examen contient toutes les énergies
  for(let k=0;k<9;k++){const x=16+k*44;[1,0,2].forEach((c,j)=>{Q(x,24+j*38,20,34,E[c],7)})}},
()=>{ // deux tensions en alternance
  const p=50;for(let k=0;k<8;k++){const x=2+k*p,hi=k%2;L(x+3,hi?28:130,x+p-3,hi?28:130,hi?'#fff':E[2],6,12);
    if(k<7)L(x+p,31,x+p,127,'rgba(200,215,255,.55)',1.3,2)}},
()=>{ // même détail, gros pixels puis pixels fins
  for(const [x0,q] of [[76,17],[318,3]])for(let y=-68;y<68;y+=q)for(let x=-68;x<68;x+=q){let v=0,n=0;for(let a=.17;a<1;a+=.33)for(let b=.17;b<1;b+=.33){v+=spiral(x+a*q,y+b*q);n++}
    v/=n;Q(x0+x,M+y,q-(q>5?1.5:.2),q-(q>5?1.5:.2),`rgba(${150+105*v|0},${185+70*v|0},255,${.07+.93*Math.pow(v,.8)})`)}
  L(164,M,232,M,'#fff',2,5);L(224,M-7,232,M,'#fff',2,5);L(224,M+7,232,M,'#fff',2,5)},
()=>{ // le bruit disparaît
  for(let y=6;y<152;y+=4)for(let x=4;x<399;x+=4){const u=(x-201)/190,v=(y-M)/68,r=u*u+v*v;if(r>1)continue;
    let k=.30+(r>.86?.62:0);for(const [a,b,c,d,e] of [[-.42,0,.22,.5,-.22],[.42,0,.22,.5,-.22],[0,.45,.1,.24,.6],[0,-.25,.13,.28,.35]]){if(((u-a)/c)**2+((v-b)/d)**2<1)k+=e}
    const s=Math.max(0,1-x/250);k+=(rnd()-.5)*1.5*s;k=Math.max(0,Math.min(1,k));Q(x,y,4.1,4.1,`rgba(${120+135*k|0},${165+90*k|0},255,${.10+.90*k})`)}},
()=>{ // faisceau étroit ou large sur le cœur
  const heart=(x,s)=>{g.beginPath();g.moveTo(x,M+42*s);g.bezierCurveTo(x-62*s,M-2*s,x-38*s,M-50*s,x,M-20*s);g.bezierCurveTo(x+38*s,M-50*s,x+62*s,M-2*s,x,M+42*s)};
  for(const [x,w] of [[92,26],[300,128]]){heart(x,1.12);g.fillStyle='rgba(130,165,255,.28)';g.fill();
    g.save();g.beginPath();g.rect(x-w/2,0,w,H);g.clip();const f=g.createLinearGradient(0,0,0,H);f.addColorStop(0,'rgba(200,220,255,.62)');f.addColorStop(1,'rgba(200,220,255,.10)');g.fillStyle=f;g.fillRect(x-w/2,0,w,H);
    heart(x,1.12);g.fillStyle='#fff';g.fill();g.restore();
    L(x-w/2,2,x-w/2,H-2,'#fff',1.5,4);L(x+w/2,2,x+w/2,H-2,'#fff',1.5,4)}},
()=>{ // en développement, puis autorisé aux USA et en Europe
  g.setLineDash([7,7]);g.strokeStyle='#fff';g.lineWidth=2.5;g.beginPath();g.arc(56,M,34,0,7);g.stroke();
  g.beginPath();g.moveTo(96,M);g.bezierCurveTo(180,M,190,42,274,42);g.moveTo(96,M);g.bezierCurveTo(180,M,190,116,274,116);g.stroke();g.setLineDash([]);
  for(const y of [42,116]){D(312,y,31,'#fff',14);g.strokeStyle='#00126E';g.lineWidth=5;g.lineCap='round';g.lineJoin='round';g.beginPath();g.moveTo(299,y+1);g.lineTo(308,y+11);g.lineTo(326,y-10);g.stroke();g.lineCap='butt'}}];
T.forEach((f,i)=>{g.save();g.translate((i%4)*430,(i/4|0)*180);g.beginPath();g.rect(0,0,W,H);g.clip();f();g.restore()});
"""


def drawings(work):
    html = (f'<!doctype html><html><body style="margin:0"><canvas id="c" width="3840" height="2160" '
            f'style="width:1920px;height:1080px"></canvas><script>{JS}{DRAW}</script></body></html>')
    sheet = Image.open(render(work, "draw", html, clear_bg=True))
    out = []
    for i in range(8):
        x, y = (i % 4) * 860, (i // 4) * 360
        out.append(work / f"draw{i}.png")
        sheet.crop((x, y, x + 806, y + 316)).save(out[-1])
    return out


LEXICON = [[t, "La définition en une ou deux phrases simples."] for t in (
    "Comptage photonique", "Spectral", "Spectral à chaque examen", "kV-switching",
    "Ultra-haute résolution", "Reconstruction par IA", "Couverture", "Autorisations")]


def s_lexicon(prs, work, _, content):
    """Huit notions, huit dessins : l'image explique, le texte confirme."""
    dw, dh, gap = 2.8, 1.098, (CW - 4 * 2.8) / 3
    ys = (1.95, 4.4)
    band = "".join(light(960, (y + dh / 2) * PX, 2100, 210, "#1a4fe0", 60, .55) for y in ys)
    bg = render(work, "lexicon", page(band))
    P = Page(prs, 5, "RSNA – Petit lexique", bg_to_jpeg(bg, work / "lexicon.jpg"), "Petit lexique pour parler CT",
             "Les termes techniques du RSNA expliqués simplement")
    for i, (a, b) in enumerate(content.get("lexicon", LEXICON)):
        x, y = MX + (i % 4) * (dw + gap), ys[i // 4]
        P.t(f"Mot {i + 1}", x, y + dh + .12, dw + .1, .3, 16, INK, a, True)
        P.t(f"Mot {i + 1} – Définition", x, y + dh + .44, dw + .1, .66, 13, BODY, b)
    s = P.slide("Chaque dessin montre l'idée du mot. Si vous changez un mot, changez aussi son dessin "
                "(clic droit > Changer l'image) ou déplacez-les ensemble.")
    for i, f in enumerate(drawings(work)):
        picture_behind(s, f, (MX + (i % 4) * (dw + gap), ys[i // 4], dw, dh), f"Dessin {i + 1}", f"Illustration de la notion {i + 1}")


def build(photos, out, font, content):
    ims = [load_product(photos / f"produit{i}.png") for i in (1, 2, 3)]
    ims = [im.crop(im.getchannel("A").point(lambda v: 255 * (v > 90)).getbbox()) for im in ims]
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(SW), Inches(SH)
    setup_theme(prs, font)
    m = prs.slide_master.shapes._spTree
    for el in list(m)[2:]:                       # le masque garde titre et corps ; date, pied, numéro sont refaits
        ph = el.find(".//" + qn("p:ph"))
        if ph is not None and ph.get("type") in ("dt", "ftr", "sldNum"):
            m.remove(el)
    for shp, (x, y, w, h) in zip(prs.slide_master.placeholders, [(MX, .74, 9, .58), (MX, 1.98, CW, 4.8)]):
        shp.left, shp.top, shp.width, shp.height = (Inches(v) for v in (x, y, w, h))
    sp(m, 900, "Mention", MX, FOOT_Y + .13, 7, .14, 7, LIGHT, prompt="Philips internal use only · © 2026 Koninklijke Philips N.V.")
    sp(m, 901, "Logo (remplacer par le logo officiel)", SW - MX - 2, FOOT_Y + .02, 2, .24, 12, INK, True, prompt="PHILIPS", algn="r")
    with tempfile.TemporaryDirectory() as d:
        for f in (s_agenda, s_glance, s_trends, s_rivals, s_answers, s_lexicon):
            f(prs, Path(d), ims, content)
        for lay in list(prs.slide_layouts)[6:]:
            prs.slide_layouts.remove(lay)
        out.parent.mkdir(parents=True, exist_ok=True)
        prs.save(out)
    return out


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--photos", default=str(ROOT / "livrables/photos"))
    ap.add_argument("--out", default=str(ROOT / "livrables/RSNA_2026_Deck_Template.pptx"))
    ap.add_argument("--font", default="Neue Frutiger World")
    ap.add_argument("--content", default=str(ROOT / "livrables/rsna_contenu.json"))
    a = ap.parse_args()
    c = Path(a.content)                          # textes réels : fichier local, jamais versionné
    print(build(Path(a.photos), Path(a.out), a.font, json.loads(c.read_text()) if c.exists() else {}))
