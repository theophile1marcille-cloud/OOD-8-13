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
import argparse, hashlib, os, re, shutil, subprocess, tempfile
from pathlib import Path
from xml.sax.saxutils import escape

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR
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


def render(work, name, html, size=(1920, 1080)):
    (work / "render.js").write_text(RENDER_JS)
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
def s_agenda(prs, work, _):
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


def s_glance(prs, work, _):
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


def s_trends(prs, work, _):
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


STATUS = [("●", "Commercialisé"), ("◐", "Autorisation en cours"), ("○", "Annoncé, pas encore vendu")]


def s_rivals(prs, work, _):
    cols = [2.0, 3.55, 4.25, CW - 9.8]
    bx = (MX + cols[0] + cols[1]) * PX
    beam = (f'<div style="position:absolute;left:{bx - 40}px;top:285px;width:{cols[2] * PX + 40}px;height:760px;'
            'background:linear-gradient(180deg,rgba(60,115,245,.60),rgba(20,75,215,.50) 45%,rgba(11,63,196,.18));'
            'filter:blur(46px)"></div>')
    bg = render(work, "rivals", page(beam))
    P = Page(prs, 3, "RSNA – Annonces des concurrents", bg_to_jpeg(bg, work / "rivals.jpg"), "Ce que la concurrence a annoncé",
             "Six constructeurs, leur nouveauté, et ce qu'il faut en comprendre.")
    s = P.slide("Tableau natif : cliquez dans une cellule pour écrire. Statut : copiez le rond et le libellé depuis la "
                "légende sous le tableau. Chaque affirmation sur un concurrent doit avoir sa source en bas de page.")
    hh, rh = .36, .73
    gf = s.shapes.add_table(7, 4, Inches(MX), Inches(1.86), Inches(CW), Inches(hh + 6 * rh))
    gf.name = "Tableau des annonces"
    tbl = gf.table
    tp = tbl._tbl.tblPr
    for k in list(tp.attrib):
        del tp.attrib[k]
    tp.set("firstRow", "1")
    tp.find(qn("a:tableStyleId")).text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # sans style ni quadrillage
    for c, w in zip(tbl.columns, cols):
        c.width = Inches(w)
    for r, h in zip(tbl.rows, [hh] + [rh] * 6):
        r.height = Inches(h)

    def cell(r, c, paras, anchor=MSO_ANCHOR.MIDDLE):
        ce = tbl.cell(r, c)
        ce.vertical_anchor = anchor
        ce.margin_left, ce.margin_right = Inches(0 if c == 0 else .14), Inches(.14)
        ce.margin_top = ce.margin_bottom = Inches(.04)
        tf = ce.text_frame
        for k, runs in enumerate(paras):
            p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
            for text, size, color, bold, font in runs:
                q = p.add_run()
                q.text, q.font.size, q.font.bold = text, Pt(size), bold
                q.font.color.rgb = RGBColor.from_string(color)
                if font:
                    q.font.name = font
                    etree.SubElement(q.font._element, qn("a:ea")).set("typeface", font)
        pr = ce._tc.get_or_add_tcPr()
        for k, tag in enumerate(("a:lnL", "a:lnR", "a:lnT", "a:lnB")):
            on = tag == "a:lnB" and r < 6
            pr.insert(k, etree.fromstring(
                f'<{tag} {NS} w="{9525 if on else 0}">' + (f'<a:solidFill><a:srgbClr val="{"A9B4E0" if r == 0 else "4A5CB0"}"/></a:solidFill>' if on else "<a:noFill/>") + f"</{tag}>"))

    for c, h in enumerate(["Constructeur", "Ce qu'il a présenté", "Ce que ça veut dire", "Où ça en est"]):
        cell(0, c, [[(h, 12, INK if c == 2 else GREY, c == 2, None)]])
    for i in range(6):
        g, lab = STATUS[(0, 0, 1, 2, 0, 2)[i]]
        cell(i + 1, 0, [[(f"Concurrent {i + 1}", 16, INK, True, None)]])
        cell(i + 1, 1, [[("Nom de la nouveauté", 14, INK, False, None)],
                        [("Produit" if i % 2 == 0 else "Technologie", 12, LIGHT, False, None)]])
        cell(i + 1, 2, [[("L'explication en une phrase, comme si vous la racontiez à un client.", 14, INK, False, None)]])
        cell(i + 1, 3, [[(g + "  ", 13, INK, False, "Segoe UI Symbol"), (lab.split(",")[0], 13, INK, False, None)]])
    lg = s.shapes.add_textbox(Inches(MX), Inches(6.72), Inches(CW), Inches(.24))
    lg.name = "Légende des statuts"
    tf = lg.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for k, (g, lab) in enumerate(STATUS):
        for text, font in ((g + "  ", "Segoe UI Symbol"), (lab + ("          " if k < 2 else ""), None)):
            q = tf.paragraphs[0].add_run()
            q.text, q.font.size = text, Pt(11)
            q.font.color.rgb = RGBColor.from_string(GREY)
            if font:
                q.font.name = font
                etree.SubElement(q.font._element, qn("a:ea")).set("typeface", font)


def s_answers(prs, work, ims):
    rect = fit(ims[2], (4.15, 2.1, 4.85, 3.75))
    bg = render(work, "answers", page(studio(980, 560, .95) + DEEP + shadow(rect)))
    P = Page(prs, 4, "RSNA – Comment répondre", bg_to_jpeg(bg, work / "answers.jpg"), "Comment répondre à la concurrence",
             "Quatre points forts à avoir en tête, produit ou technologie.")
    w = 3.3
    for i, (x, y) in enumerate([(MX, 2.0), (SW - MX - w, 2.0), (MX, 4.5), (SW - MX - w, 4.5)]):
        P.line(x, y, w, hero=True)
        P.t(f"Réponse {i + 1} – Nom", x, y + .15, w, .4, 21, INK, "Produit ou techno", True)
        P.t(f"Réponse {i + 1} – Face à", x, y + .57, w, .25, 13, GREY, "Face à : l'annonce du concurrent")
        P.t(f"Réponse {i + 1} – Argument", x, y + .92, w, .68, 14, BODY, "Notre avantage, expliqué simplement et avec un exemple concret.")
        P.t(f"Réponse {i + 1} – À dire", x, y + 1.64, w, .5, 14, INK, "« La phrase à dire au client. »", True)
    s = P.slide("Pour chaque point : ce qu'on met en avant, l'annonce à laquelle ça répond, l'argument, puis la phrase à dire. "
                "Photo remplaçable : clic droit > Changer l'image.")
    f = work / "p3.png"
    ims[2].save(f)
    picture_behind(s, f, rect, "Photo produit", "Scanner Philips")


LEXICON = [
    ("Statif", "Le grand anneau du scanner. À l'intérieur, le tube et les détecteurs tournent autour du patient."),
    ("Tube à rayons X", "La source des rayons X. Plus il est puissant et endurant, plus on enchaîne les examens."),
    ("Détecteur", "Il capte les rayons qui ont traversé le corps et les transforme en signal, puis en image."),
    ("Dose", "La quantité de rayons X reçue par le patient. On cherche la plus faible qui donne une image utile."),
    ("Imagerie spectrale", "Elle distingue les énergies des rayons X et donne des indices sur la composition des tissus."),
    ("Comptage photonique", "Le détecteur compte les photons un par un et mesure leur énergie. On dit aussi PCCT."),
    ("Reconstruction", "Le calcul qui transforme les données brutes en images. L'IA aide à en réduire le bruit."),
    ("Résolution", "Spatiale : le plus petit détail visible. Temporelle : la capacité à figer un organe qui bouge."),
]


def s_lexicon(prs, work, ims):
    x, y, w, h = rect = fit(ims[1], (.5, 2.75, 3.95, 3.3))
    bg = render(work, "lexicon", page(studio(400, 640, .72) + shadow(rect)))
    P = Page(prs, 5, "RSNA – Petit lexique", bg_to_jpeg(bg, work / "lexicon.jpg"), "Petit lexique pour parler CT",
             "Huit mots suffisent pour suivre la conversation.")
    cw, xs = 3.6, (5.2, SW - MX - 3.6)
    for i, (a, b) in enumerate(LEXICON):
        cx, cy = xs[i // 4], 1.98 + (i % 4) * 1.24
        P.line(cx, cy, cw)
        P.t(f"Mot {i + 1}", cx, cy + .12, cw, .3, 17, INK, a, True)
        P.t(f"Mot {i + 1} – Définition", cx, cy + .45, cw, .66, 13, BODY, b)
    s = P.slide("Définitions génériques proposées comme base : à relire et valider avant diffusion. "
                "Les repères sur la machine situent les pièces dont on parle.")
    f = work / "p2.png"
    ims[1].save(f)
    picture_behind(s, f, rect, "Photo produit", "Scanner Philips : statif, tunnel et table")
    # repères : (libellé, point visé en fraction de la photo, position du texte)
    for lab, fx, fy, ty, up in [("Statif", .86, .02, y - .42, True), ("Tunnel", .655, .22, y - .42, True), ("Table", .13, .50, y + .20 * h, True)]:
        px_, py_ = x + fx * w, y + fy * h
        a, b = (ty + .24, py_) if up else (py_, ty)
        c = hairline(s, px_, a, .001, name=f"Repère {lab}", alpha=.9)
        c.width, c.height = 0, Inches(b - a)
        tb = s.shapes.add_textbox(Inches(px_ - .5), Inches(ty), Inches(1), Inches(.22))
        tb.name = f"Repère {lab} – texte"
        tf = tb.text_frame
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.alignment = 2
        q = p.add_run()
        q.text, q.font.size = lab, Pt(13)
        q.font.color.rgb = RGBColor.from_string(INK)


def build(photos, out, font):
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
            f(prs, Path(d), ims)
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
    a = ap.parse_args()
    print(build(Path(a.photos), Path(a.out), a.font))
